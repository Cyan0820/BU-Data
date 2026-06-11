import os
import subprocess
import time

# 定义脚本执行顺序
SCRIPT_ORDER = [
    # 日数据脚本
    "日数据-第二步-项目损益表数据源.py",
    "日数据-第三步-渠道成本.py",
    "日数据-第四步-IP成本.py",
    "日数据-第四步-CP成本.py",
    "日数据-第五步-日数据整合.py",
    "日数据-第六步-分币种保存.py",

    # HC脚本
    "人力-第一步-成本.py",
    "人力-第一步-HC.py",

    # 月数据脚本
    "月数据-第一步-原始数据源（新）.py",
    "月数据-第二步-台湾市场投入.py",
    "月数据-第三步-固定成本筛选（考核）.py",
    "月数据-第三步-变动成本筛选（入账）-递延.py",
    "月数据-第四步-分币种保存.py",
    
    # 生成日数据脚本
    "生成日数据-第一步-固定成本日数据.py",
    "生成日数据-第二步-HC日数据.py",

    # 生成预测数脚本
    "生成预测数-第一步-固定成本日数据预测.py",
    "生成预测数-第二步-HC日数据预测.py",  
    
    # 展示报表数据源脚本
    "展示报表数据源-第一步-生成台湾分成数据源.py",
    "展示报表数据源-第二步-日数据买量成本补差.py",
    "展示报表数据源-第三步-无理论值游戏递延科目补差.py",
    "展示报表数据源-第四步-生成查询数据源.py",
    "展示报表数据源-第五步-SG1的CP成本.py",
    "展示报表数据源-第五步半-ROR国服CP成本管报调整.py",
    "展示报表数据源-第六步-添加临时数据源.py",
    # 展示报表脚本
    "展示报表-第一步-可视化查询（月报）.py",
    "展示报表-第六步-月报海燕.py"
]

def run_script(script_name):
    """执行单个脚本"""
    # 根据脚本类型确定目录路径
    script_type = script_name.split('-')[0]
    if script_type == '日数据':
        dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/处理日数据")
    elif script_type == '月数据':
        if '递延' in script_name:
            dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/递延变动")
        else:
            dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/不递延固定")
    elif script_type == '生成日数据':
        dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/生成日数据")
    elif script_type == '展示报表数据源':
        dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/展示报表数据源")
    elif script_type == '展示报表':
        dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/展示报表")
    elif script_type == '人力':
        dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/人力")
    else:
        dir_path = os.path.join("/Users/yuqingchen/Desktop/LX系统化/脚本/生成预测数")
    
    script_path = os.path.join(dir_path, script_name)
    if not os.path.exists(script_path):
        print(f"脚本不存在: {script_path}")
        return False
    
    print(f"正在执行: {script_name}")
    try:
        result = subprocess.run(["python3", script_path], check=True)
        if result.returncode == 0:
            print(f"{script_name} 执行成功")
            return True
    except subprocess.CalledProcessError as e:
        print(f"{script_name} 执行失败: {e}")
        return False
    
    time.sleep(1)  # 短暂等待确保文件写入完成
    return False

def main():
    """主执行函数"""
    print("开始执行日数据处理流程")
    
    for script in SCRIPT_ORDER:
        if not run_script(script):
            print(f"脚本执行中断: {script}")
            return
    
    print("所有脚本执行完成")

if __name__ == "__main__":
    main()
