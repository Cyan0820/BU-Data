import os
import subprocess
import time

SCRIPT_ORDER = [
    "handle-汇率.py",
    "日报模板更新.py",
    "快报模板更新.py",
    "月报模板更新.py",
    "月报模板更新-海燕格式.py",
    "经营月会大表模板更新.py",
]

SCRIPT_DIR = "/Users/yuqingchen/Desktop/LX系统化/脚本/模版刷新"

def run_script(script_name):
    script_path = os.path.join(SCRIPT_DIR, script_name)
    if not os.path.exists(script_path):
        print(f"脚本不存在: {script_path}")
        return False

    print(f"正在执行: {script_name}")
    try:
        result = subprocess.run(["python3", script_path], check=True)
        if result.returncode == 0:
            print(f"{script_name} 执行成功")
            time.sleep(1)
            return True
    except subprocess.CalledProcessError as e:
        print(f"{script_name} 执行失败: {e}")
        return False
    return False

def main():
    print("开始执行月初刷新流程")
    for script in SCRIPT_ORDER:
        if not run_script(script):
            print(f"流程中断: {script}")
            return
    print("月初刷新完成")

if __name__ == "__main__":
    main()
