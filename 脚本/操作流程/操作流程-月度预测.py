import os
import subprocess
import time

# 定义脚本执行顺序
SCRIPT_ORDER = {
    # 月数据处理脚本
    "月数据处理": [
        "不递延-第一步-原始数据.py",
        "不递延-第二步-变动成本整理.py",
        "月数据-第三步-变动成本筛选（入账）-递延.py"
    ],
    # 不递延脚本
    "不递延": [
        "月度预测-不递延-第一步-计提数值.py",
        "月度预测-不递延-第二步-日数据转入账理论值.py",
        "月度预测-不递延-第三步-实际数合并.py",
        "月度预测-不递延-第四步-计提比例.py",
        "月度预测-不递延-第五步-固定成本比例.py",
        "月度预测-不递延-第六步-输出待刷新预测比例.py",
        "月度预测-不递延-第七步-一级游戏转预测游戏.py",
        "月度预测-不递延-第八步-占流水比例科目匹配.py",
        "月度预测-不递延-第九步-占二级流水比例科目匹配.py",
        "月度预测-不递延-第十步-预测数据合并.py",
        "月度预测-不递延-第十一步-当年数据.py"
    ],
    # 递延脚本
    "递延": [
        "月度预测-递延-第一步-月流水转日流水.py",
        "月度预测-递延-第二步-跑递延的流水.py",
        "月度预测-递延-第三步-预测数流水递延.py",
        "月度预测-递延-第四步-实际数月递延率.py",
        "月度预测-递延-第四步-实际数渠道成本月递延率.py",
        "月度预测-递延-第五步-生成月递延率.py",
        "月度预测-递延-第六步-当年数据.py"
    ],
    # 樱琪格式脚本
    "处理樱琪格式": [
        "樱琪格式-第一步-生成展示报表.py",
        "樱琪格式-第二步-九游摊销处理.py",
        "樱琪格式-第三步-合并FY26数据.py"
    ],
    # 版本对比(月初版 vs 当前最新版, 直接读月度预测历史.duckdb, 不写中间数据)
    "版本对比": [
        "月度预测版本对比.py"
    ]
}

def run_script(script_name, sub_dir):
    """执行单个脚本"""
    if sub_dir == "月数据处理":
        # 根据脚本名称判断使用哪个子目录
        if "不递延" in script_name:
            base_path = "/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/不递延变动"
        else:
            base_path = "/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/递延变动"
        script_path = os.path.join(base_path, script_name)
    elif sub_dir == "版本对比":
        # 直接挂在 处理月度预测/ 根目录
        script_path = f"/Users/yuqingchen/Desktop/LX系统化/脚本/处理月度预测/{script_name}"
    else:
        base_path = "/Users/yuqingchen/Desktop/LX系统化/脚本/处理月度预测"
        script_path = os.path.join(base_path, sub_dir, script_name)
    
    if not os.path.exists(script_path):
        print(f"脚本不存在: {script_path}")
        return False
    
    print(f"正在执行: {script_name}")
    try:
        env = os.environ.copy()
        env.pop("LX_FORECAST_NEW_MODE", None)
        env.pop("LX_FORECAST_START_MONTH", None)
        result = subprocess.run(["python3", script_path], check=True, env=env)
        if result.returncode == 0:
            print(f"{script_name} 执行成功")
            return True
    except subprocess.CalledProcessError as e:
        print(f"{script_name} 执行失败: {e}")
        return False
    
    time.sleep(1)  # 短暂等待确保文件写入完成
    return False

def process_directory(dir_name):
    """处理指定目录下的所有脚本"""
    print(f"\n开始执行 {dir_name} 目录下的脚本")
    for script in SCRIPT_ORDER[dir_name]:
        if not run_script(script, dir_name):
            print(f"脚本执行中断: {script}")
            return False
    print(f"{dir_name} 目录下的所有脚本执行完成")
    return True

def main():
    """主执行函数"""
    print("开始执行月度预测处理流程")
    
    # 按顺序执行各目录的脚本
    directories = ["月数据处理", "不递延", "递延", "处理樱琪格式", "版本对比"]
    
    for dir_name in directories:
        if not process_directory(dir_name):
            return

    print("\n所有脚本执行完成")

    # 末尾挂月度预测校验 (不阻塞, 仅打印告警 + 写报告)
    print("\n" + "=" * 60)
    print("跑月度预测产物校验")
    print("=" * 60)
    env = os.environ.copy()
    env.pop("LX_FORECAST_NEW_MODE", None)
    env.pop("LX_FORECAST_START_MONTH", None)
    subprocess.run(['python3',
                    '/Users/yuqingchen/Desktop/LX系统化/脚本/数据验证/月度预测校验.py'],
                   check=False, env=env)

if __name__ == "__main__":
    main()
