import pandas as pd
import argparse
import os
import sys
import io
import numpy as np
import re
import urllib.request
import json

# 强制标准输出使用 UTF-8
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def clean_number(val):
    """清理数字字符串，处理千分位和非数字字符"""
    if pd.isna(val):
        return 0.0
    s = str(val).replace(',', '').strip()
    if s == '--' or s == '-' or s == '':
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0

def normalize_text(text):
    return re.sub(r"\s+", "", str(text)).replace("：", ":").strip()

def find_row_value(df, keywords, col_idx):
    """在 DataFrame 中模糊查找包含关键字的行，并返回指定列的值"""
    normalized_keywords = [normalize_text(k) for k in keywords]
    
    for index, row in df.iterrows():
        metric_name = normalize_text(row.iloc[0])
        
        if metric_name in ("", "nan", "None"):
            continue
            
        # 第一优先级：完全匹配
        for kw in normalized_keywords:
            if kw == metric_name:
                if col_idx < len(row):
                    return clean_number(row.iloc[col_idx])
        
        # 第二优先级：包含匹配，但过滤“差额/平衡项目”等干扰项
        if "差额" in metric_name or "平衡项目" in metric_name:
            continue
            
        for kw in normalized_keywords:
            if len(kw) > 2 and kw in metric_name:
                if col_idx < len(row):
                    return clean_number(row.iloc[col_idx])
    return 0.0

def load_excel_smart(file_path):
    """智能读取 Excel，自动寻找表头行"""
    try:
        raw_df = pd.read_excel(file_path, header=None, nrows=20, engine='openpyxl')
    except Exception as e:
        print(f"Error reading excel {file_path}: {e}", file=sys.stderr)
        return None

    best_header_idx = -1
    max_matches = 0
    
    for idx, row in raw_df.iterrows():
        matches = 0
        row_str = " ".join([str(x) for x in row.values])
        if "年报" in row_str: matches += 2
        if "季报" in row_str: matches += 2
        if "20" in row_str: matches += 1
        if "期末" in row_str: matches += 1
        
        if matches > max_matches:
            max_matches = matches
            best_header_idx = idx
    
    if best_header_idx == -1:
        best_header_idx = 0
        print(f"DEBUG [{os.path.basename(file_path)}]: No header pattern found, using row 0", file=sys.stderr)
    else:
        print(f"DEBUG [{os.path.basename(file_path)}]: Found header at row {best_header_idx}", file=sys.stderr)

    df = pd.read_excel(file_path, header=best_header_idx, engine='openpyxl')
    return df

def generate_insight_with_llm(metrics_data, file_name):
    """调用 OpenClaw Gateway 生成点评"""
    api_url = "http://127.0.0.1:18789/v1/chat/completions"
    gateway_token = os.environ.get("OPENCLAW_GATEWAY_TOKEN", "")
    model_name = os.environ.get("OPENCLAW_MODEL", "anthropic/claude-opus-4-6")
    
    system_prompt = """你是一位拥有10年经验的知名券商首席分析师（如中金、高盛）。
请根据提供的财务数据摘要，撰写一段简短精炼、观点鲜明的业绩点评（Insight）。
要求：
1. 风格专业，使用金融术语（如“超预期”、“剪刀差”、“经营杠杆”、“高质量增长”等）。
2. 不要简单罗列数字，而是解释数字背后的经营含义。
3. 重点关注：成长性（营收/净利匹配度）、盈利质量（毛利/净利/现金流）、资产结构。
4. 输出格式为 Markdown，不超过 200 字。"""
    
    # 简化数据，只传有意义的字段
    clean_data = {k: v for k, v in metrics_data.items() if v}
    user_prompt = f"分析对象：{file_name}\n数据摘要：\n{json.dumps(clean_data, ensure_ascii=False, indent=2)}"
    
    payload = {
        "model": model_name,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ],
        "temperature": 0.3
    }
    
    headers = {'Content-Type': 'application/json'}
    if gateway_token:
        headers['Authorization'] = f"Bearer {gateway_token}"
    else:
        print("LLM Call Skipped: OPENCLAW_GATEWAY_TOKEN is not set.", file=sys.stderr)
        return None

    try:
        req = urllib.request.Request(api_url, data=json.dumps(payload).encode('utf-8'), headers=headers)
        with urllib.request.urlopen(req, timeout=30) as response:
            result = json.loads(response.read().decode('utf-8'))
            return result['choices'][0]['message']['content']
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="replace")
        print(f"LLM Call Failed: HTTP {e.code} {e.reason} - {body}", file=sys.stderr)
        return None
    except Exception as e:
        print(f"LLM Call Failed: {e}", file=sys.stderr)
        return None

def analyze_financials(file_paths):
    reports = []
    
    key_map = {
        "revenue": ["营业总收入", "营业收入"],
        "cost": ["营业成本"],
        "net_income_parent": ["归属于母公司所有者的净利润", "归属于母公司股东的净利润", "净利润"],
        "cash_flow_op": ["经营活动产生的现金流量净额"],
        "equity": ["归属于母公司所有者权益合计", "归属于母公司股东权益合计", "所有者权益合计"],
        "eps": ["基本每股收益(元)", "基本每股收益"],
        "total_assets": ["资产总计"]
    }

    for file_path in file_paths:
        try:
            df = load_excel_smart(file_path)
            if df is None: continue
            
            # 1. 确定时间列
            cols = df.columns
            valid_data_cols = []
            
            print(f"DEBUG [{os.path.basename(file_path)}]: Columns: {list(cols)}", file=sys.stderr)
            
            for i, col in enumerate(cols):
                col_str = str(col)
                if "年报" in col_str or "季报" in col_str or "20" in col_str or "期末" in col_str or "本期" in col_str:
                    valid_data_cols.append(i)
            
            if len(valid_data_cols) < 2:
                print(f"WARNING: Could not identify time columns automatically. Falling back to last two columns.", file=sys.stderr)
                current_col_idx = df.shape[1] - 1
                prev_col_idx = df.shape[1] - 2
                current_period = str(cols[current_col_idx])
                prev_period = str(cols[prev_col_idx])
            else:
                current_col_idx = valid_data_cols[-1]
                prev_col_idx = valid_data_cols[-2]
                current_period = str(cols[current_col_idx])
                prev_period = str(cols[prev_col_idx])

            # 2. 提取基础数据
            data = {}
            for key, keywords in key_map.items():
                curr_val = find_row_value(df, keywords, current_col_idx)
                prev_val = find_row_value(df, keywords, prev_col_idx)
                data[key] = {"curr": curr_val, "prev": prev_val}

            # 3. 计算衍生指标
            metrics = []
            metrics_for_llm = {} # 准备给 LLM 的简化数据
            
            # Helper to add metric
            def add_metric(name, val, change, dim):
                if isinstance(val, float): val_str = f"{val:,.2f}"
                else: val_str = str(val)
                
                change_raw = change
                if isinstance(change, float):
                    if "利率" in name or "率" in name:
                        change_str = f"{change*100:+.2f} pct"
                        icon = "🔺" if change > 0 else "🔻"
                    else:
                        change_str = f"{change*100:+.2f}%"
                        if change > 0.2: icon = "🚀"
                        elif change < -0.2: icon = "📉"
                        else: icon = ""
                else:
                    change_str = str(change)
                    icon = ""
                
                metrics.append(f"| **{name}** | {val_str} | {change_str} {icon} | {dim} |")
                
                # 记录给 LLM
                metrics_for_llm[name] = {
                    "本期": val_str,
                    "同比变动": change_str
                }

            # (1) 营收
            rev = data["revenue"]
            if rev["prev"] != 0:
                rev_growth = (rev["curr"] - rev["prev"]) / abs(rev["prev"])
                add_metric("营业总收入", rev["curr"], rev_growth, "规模扩张速度")
            
            # (2) 净利
            ni = data["net_income_parent"]
            if ni["prev"] != 0:
                ni_growth = (ni["curr"] - ni["prev"]) / abs(ni["prev"])
                add_metric("归母净利润", ni["curr"], ni_growth, "最终盈利表现")

            # (3) 毛利率
            cost = data["cost"]
            if rev["curr"] != 0 and cost["curr"] != 0:
                gm_curr = (rev["curr"] - cost["curr"]) / rev["curr"]
                gm_prev = (rev["prev"] - cost["prev"]) / rev["prev"] if rev["prev"] != 0 else 0
                add_metric("毛利率", f"{gm_curr*100:.2f}%", gm_curr - gm_prev, "产品定价权")
            
            # (4) 净利率
            if rev["curr"] != 0 and ni["curr"] != 0:
                nm_curr = ni["curr"] / rev["curr"]
                nm_prev = ni["prev"] / rev["prev"] if rev["prev"] != 0 else 0
                add_metric("净利率", f"{nm_curr*100:.2f}%", nm_curr - nm_prev, "综合盈利能力")

            # (5) 现金流
            cf = data["cash_flow_op"]
            if cf["prev"] != 0:
                cf_growth = (cf["curr"] - cf["prev"]) / abs(cf["prev"])
                add_metric("经营现金流净额", cf["curr"], cf_growth, "造血能力")

            # (6) 资产负债
            total_assets = data["total_assets"]
            equity = data["equity"]
            if total_assets["prev"] != 0:
                assets_growth = (total_assets["curr"] - total_assets["prev"]) / abs(total_assets["prev"])
                add_metric("资产总计", total_assets["curr"], assets_growth, "资产规模")
            if total_assets["curr"] > 0 and equity["curr"] > 0:
                debt_ratio_curr = (total_assets["curr"] - equity["curr"]) / total_assets["curr"]
                debt_ratio_prev = (total_assets["prev"] - equity["prev"]) / total_assets["prev"] if total_assets["prev"] > 0 else 0
                add_metric("资产负债率", f"{debt_ratio_curr*100:.2f}%", debt_ratio_curr - debt_ratio_prev, "杠杆水平")

            # 生成报告片段
            file_name = os.path.basename(file_path).replace(".xlsx", "").replace("_cleaned", "")
            
            # 拼接表格 (修复空行问题)
            table_lines = [
                f"### 📊 {file_name} 深度财务分析",
                "",
                f"**分析周期**: {prev_period} -> {current_period}",
                "",
                "| 核心指标 | 本期数值 | 变动幅度 (同比) | 分析维度 |",
                "|---|---|---|---|",
            ]
            table_lines.extend(metrics)
            
            segment = "\n".join(table_lines)

            # 财务诊断 (Hybrid: LLM > Rule-based)
            segment += "\n\n#### 💡 财务诊断 (AI Insight)\n\n"
            
            llm_insight = generate_insight_with_llm(metrics_for_llm, file_name)
            
            if llm_insight:
                segment += f"{llm_insight}\n"
            else:
                # 降级到 Rule-based
                segment += "> *LLM 服务未响应，显示基础规则诊断：*\n\n"
                if data["revenue"]["curr"] > 0 and data["net_income_parent"]["curr"] > 0 and data["revenue"]["prev"] > 0:
                     rev_g = (data["revenue"]["curr"] - data["revenue"]["prev"]) / data["revenue"]["prev"]
                     ni_g = (data["net_income_parent"]["curr"] - data["net_income_parent"]["prev"]) / data["net_income_parent"]["prev"]
                     
                     if ni_g > rev_g + 0.05:
                         segment += "- ✅ **利润释放超营收**: 净利润增速显著高于营收，表明公司盈利能力增强。\n"
                     elif ni_g < rev_g - 0.05:
                         segment += "- ⚠️ **增收不增利**: 净利润增速落后于营收，需警惕成本上升。\n"
            
            reports.append(segment)

        except Exception as e:
            import traceback
            traceback.print_exc(file=sys.stderr)
            reports.append(f"❌ 分析失败 {file_path}: {str(e)}")

    final_md = "# 📈 上市公司业绩点评报告 (Professional)\n\n"
    final_md += "> 本报告由 SWClaw 自动生成，数据来源于上传的 Excel 财报文件。\n\n"
    final_md += "\n\n".join(reports)
    final_md += "\n\n---\n*注：本报告包含 AI 生成的观点，仅供参考，不构成投资建议。*"
    
    return final_md

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--data_sources", nargs='+', required=True)
    parser.add_argument("--output_format", default="markdown")
    parser.add_argument("--analysis_type", default="comprehensive_review")
    args = parser.parse_args()
    
    paths = []
    for p in args.data_sources:
        clean_p = p.strip("[],'\" ")
        if clean_p: paths.append(clean_p)
        
    print(analyze_financials(paths))
