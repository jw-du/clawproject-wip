import os
import sys
import json
import re
import argparse
import glob
import subprocess
import shlex

def parse_markdown_flow(file_path):
    """
    解析 Markdown Flow 文件，提取 Frontmatter 和 JSON 执行计划
    """
    with open(file_path, 'r', encoding='utf-8') as f:
        content = f.read()

    # 1. 提取 YAML Frontmatter
    frontmatter = {}
    yaml_match = re.match(r'^---\s*\n(.*?)\n---\s*\n', content, re.DOTALL)
    if yaml_match:
        yaml_str = yaml_match.group(1)
        # 简单解析 YAML (避免依赖 PyYAML)
        for line in yaml_str.split('\n'):
            if ':' in line:
                key, val = line.split(':', 1)
                frontmatter[key.strip()] = val.strip()

    # 2. 提取 JSON 执行计划
    # 查找 ```json ... ``` 代码块
    json_match = re.search(r'```json\s*\n(.*?)\n```', content, re.DOTALL)
    execution_plan = []
    if json_match:
        try:
            # 去除注释 (//)
            json_str = re.sub(r'//.*', '', json_match.group(1))
            execution_plan = json.loads(json_str)
        except json.JSONDecodeError as e:
            print(f"Error parsing JSON plan: {e}")
            sys.exit(1)
            
    return frontmatter, execution_plan

def resolve_inputs(input_args, flow_inputs_def):
    """
    解析命令行输入参数，支持通配符
    例如: --inputs "d:\\data\\*.xlsx"
    """
    resolved = {}
    
    # 假设输入参数格式为 key=value
    # 但在这个简单版本中，我们假设命令行只传了一个主要的文件列表参数
    # 或者我们解析 argparse 的未知参数
    
    # 这里为了适配 earnings-commentary flow，我们硬编码处理一下或者做得更智能
    # 我们假设 input_args 是一个字典
    
    for key, val in input_args.items():
        # 检查是否是文件路径模式
        if '*' in val or '?' in val:
            files = glob.glob(val)
            # 过滤掉 Excel 临时文件 (~$)
            files = [f for f in files if not os.path.basename(f).startswith('~$')]
            resolved[key] = files
        else:
            resolved[key] = val
            
    return resolved

def resolve_variable(value, context):
    """
    解析 {{variable}} 模板
    """
    if not isinstance(value, str):
        return value
        
    # 匹配 {{ key.subkey }}
    matches = re.findall(r'\{\{\s*([\w\.]+)\s*\}\}', value)
    if not matches:
        return value
    
    new_value = value
    for match in matches:
        parts = match.split('.')
        ref_step = parts[0]
        ref_key = parts[1] if len(parts) > 1 else None
        
        # 从上下文中查找
        if ref_step == "inputs":
            replacement = context.get('inputs', {}).get(ref_key, [])
        elif ref_step == "item":
            # 特殊变量：当前循环项
            replacement = context.get('item', match)
        else:
            # 查找步骤输出
            step_output = context.get('steps', {}).get(ref_step, {})
            replacement = step_output.get(ref_key, match)
            
        # 如果是完全匹配，则直接替换为对象（可能是列表）
        if f"{{{{ {match} }}}}" == value or f"{{{{{match}}}}}" == value:
            return replacement
            
        # 否则作为字符串替换
        new_value = new_value.replace(f"{{{{ {match} }}}}", str(replacement))
        new_value = new_value.replace(f"{{{{{match}}}}}", str(replacement))
        
    return new_value

def execute_skill(skill_name, params):
    """
    调用 Skill 脚本
    """
    # 假设 Skill 脚本位于 skills/{skill_name}/{action}.py 或类似位置
    # 这里我们简化为查找 skills/{skill_name}/*.py
    skill_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'skills', skill_name)
    
    # 查找可能的入口脚本
    script_path = None
    if skill_name == "clean-data-xls":
        script_path = os.path.join(skill_dir, "clean.py")
    elif skill_name == "earnings-analysis":
        script_path = os.path.join(skill_dir, "analyze.py")
        
    if not script_path or not os.path.exists(script_path):
        print(f"Skill script not found: {skill_name}")
        return None
        
    # 构建命令
    cmd = [sys.executable, script_path]
    
    # 将参数转换为命令行参数
    for k, v in params.items():
        if isinstance(v, list):
            cmd.append(f"--{k}")
            cmd.extend(v) # 列表展开
        else:
            cmd.append(f"--{k}")
            cmd.append(str(v))
            
    print(f"Executing: {' '.join(cmd)}")
    
    try:
        # 执行并捕获输出（先按字节读取，再做编码兜底）
        result = subprocess.run(cmd, capture_output=True, check=True)
        # 假设脚本的最后一行输出是结果（文件路径或内容）
        # 或者我们应该让脚本输出 JSON
        try:
            output = result.stdout.decode("utf-8").strip()
        except UnicodeDecodeError:
            output = result.stdout.decode("gbk", errors="replace").strip()

        if result.stderr:
            try:
                err_output = result.stderr.decode("utf-8").strip()
            except UnicodeDecodeError:
                err_output = result.stderr.decode("gbk", errors="replace").strip()
            if err_output:
                print(err_output, file=sys.stderr)
        # 简单处理：如果输出包含 "saved to: "，则提取路径
        if "saved to: " in output:
            return output.split("saved to: ")[1].strip()
        
        # 如果是 earnings-analysis，它直接打印了 Markdown 报告
        return output
        
    except subprocess.CalledProcessError as e:
        err = e.stderr.decode("utf-8", errors="replace") if isinstance(e.stderr, (bytes, bytearray)) else str(e.stderr)
        print(f"Skill execution failed: {err}")
        return None

def run_flow(flow_path, inputs):
    print(f"=== Running Flow: {flow_path} ===")
    
    # 1. 解析 Flow
    meta, plan = parse_markdown_flow(flow_path)
    print(f"Flow Name: {meta.get('name', 'Unknown')}")
    
    # 2. 准备上下文
    context = {
        'inputs': resolve_inputs(inputs, {}),
        'steps': {}
    }
    print(f"Resolved Inputs: {context['inputs']}")
    
    # 3. 执行步骤
    for step in plan:
        print(f"\n>> Step: {step['name']} ({step['id']})")
        
        # 解析参数
        params = {}
        
        # 处理 Map 类型 (循环)
        if step.get('type') == 'map':
            items = resolve_variable(step['items'], context)
            results = []
            
            print(f"   Mapping over {len(items)} items...")
            for item in items:
                # 临时上下文，加入 item
                context['item'] = item
                
                # 解析该次循环的参数
                step_params = {}
                for k, v in step['params'].items():
                    step_params[k] = resolve_variable(v, context)
                
                # 执行 Skill
                res = execute_skill(step['skill'], step_params)
                if res:
                    results.append(res)
            
            # 清理临时变量
            del context['item']
            
            # 存储结果
            context['steps'][step['id']] = {step['output_key']: results}
            print(f"   Step Output: {results}")
            
        else:
            # 普通步骤
            for k, v in step['params'].items():
                params[k] = resolve_variable(v, context)
            
            # 执行 Skill
            res = execute_skill(step['skill'], params)
            
            # 存储结果
            context['steps'][step['id']] = {step['output_key']: res}
            print(f"   Step Output: (Length: {len(str(res))})")
            
            # 如果是最后一步生成报告，打印出来
            if step.get('output_key') == 'final_report_path' or step['skill'] == 'earnings-analysis':
                print("\n=== FINAL REPORT ===\n")
                print(res)
                # 保存到文件
                with open("final_report.md", "w", encoding="utf-8") as f:
                    f.write(res)
                print("\nReport saved to final_report.md")

if __name__ == "__main__":
    # 简单模拟参数解析
    # python run_flow.py --flow flows/xxx.md --inputs "d:\*.xlsx"
    
    if len(sys.argv) < 3:
        print("Usage: python run_flow.py --flow <path> --input_files <glob>")
        sys.exit(1)
        
    flow_path = sys.argv[2] # --flow value
    input_pattern = sys.argv[4] # --input_files value
    
    # 硬编码输入键名，为了匹配 Flow 定义中的 financial_report_files
    inputs = {
        "financial_report_files": input_pattern
    }
    
    run_flow(flow_path, inputs)
