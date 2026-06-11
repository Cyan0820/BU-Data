"""
操作流程-月度预测-新模式（四级横表直录）
========================================
2026-06-03 改造产物.

与「操作流程-月度预测.py」的区别:
  - 输入: 用「月度预测流水_新格式.xlsx」(四级横表) 替代旧「月度预测流水.xlsx」(二级竖表)
  - 不递延第一步: 把已关账月份实际数回填到新模板, 并用浅绿底色标识
  - 第七步: 不再依赖「分地区流水占比」做拆分; 改为双向校验
  - 其余步骤完全沿用 (新第七步输出 schema 与旧版一致, 下游零改动)

启动前校验:
  - 新模板必须存在, 且 sheet「预测流水」含必要列
  - 否则打印引导, 不启动后续流程
"""

import os
import subprocess
import sys
import time

import pandas as pd

# ============================================================
# 配置 (与「操作流程-月度预测.py」对齐)
# ============================================================
NEW_TEMPLATE_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/预测/月度预测流水_新格式.xlsx'
NEW_TEMPLATE_SHEET = '预测流水'
NEW_MODE_START_MONTH = '202604'
REQUIRED_COLS = {'一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目'}
VALID_METRICS = {'流水', '买量成本', '营销费用'}

SCRIPT_ORDER = {
    "月数据处理": [
        "不递延-第一步-原始数据.py",
        "不递延-第二步-变动成本整理.py",
        "月数据-第三步-变动成本筛选（入账）-递延.py",
    ],
    "不递延": [
        "月度预测-不递延-第一步-更新新格式实际数.py",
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
        "月度预测-不递延-第十一步-当年数据.py",
    ],
    "递延": [
        "月度预测-递延-第一步-月流水转日流水.py",
        "月度预测-递延-第二步-跑递延的流水.py",
        "月度预测-递延-第三步-预测数流水递延.py",
        "月度预测-递延-第四步-实际数月递延率.py",
        "月度预测-递延-第四步-实际数渠道成本月递延率.py",
        "月度预测-递延-第五步-生成月递延率.py",
        "月度预测-递延-第六步-当年数据.py",
    ],
    "处理樱琪格式": [
        "樱琪格式-第一步-生成展示报表.py",
        "樱琪格式-第二步-九游摊销处理.py",
        "樱琪格式-第三步-合并FY26数据.py",
    ],
    "版本对比": [
        "月度预测版本对比.py",
    ],
}


# ============================================================
# 新模式入口校验
# ============================================================
def precheck_new_template() -> bool:
    print("=" * 60)
    print("LX 月度预测 · 新模式 (四级横表直录)")
    print("=" * 60)

    if not os.path.exists(NEW_TEMPLATE_PATH):
        print(f"\n❌ 新模板不存在: {NEW_TEMPLATE_PATH}")
        print("\n请先生成新模板:")
        print("  方式 1: 跑 _backup_20260603_预测改造/迁移_二级竖表转四级横表.py (从旧二级值拆出初值)")
        print("  方式 2: 手工新建并按四级粒度填写")
        print("\n如果你想跑旧模式, 请用「操作流程-月度预测.py」")
        return False

    try:
        df = pd.read_excel(NEW_TEMPLATE_PATH, sheet_name=NEW_TEMPLATE_SHEET)
    except ValueError:
        print(f"❌ 新模板缺 sheet 「{NEW_TEMPLATE_SHEET}」: {NEW_TEMPLATE_PATH}")
        return False
    except Exception as e:
        print(f"❌ 新模板读取失败: {e}")
        return False

    missing = REQUIRED_COLS - set(df.columns)
    if missing:
        print(f"❌ 新模板缺列: {missing}")
        return False

    df_v = df.dropna(subset=['入账科目'])
    bad = df_v[~df_v['入账科目'].isin(VALID_METRICS)]
    if not bad.empty:
        print(f"❌ 新模板入账科目存在非法值: {bad['入账科目'].unique().tolist()}")
        print(f"   允许值: {sorted(VALID_METRICS)}")
        return False

    # 四级/月份/指标统计
    df_d = df.dropna(subset=['二级游戏名称', '四级游戏名称', '入账科目'])
    month_cols = [c for c in df.columns if c not in (REQUIRED_COLS | {'币种'})]
    n_l4 = df_d['四级游戏名称'].nunique()
    n_metric = df_d['入账科目'].nunique()
    n_month = len(month_cols)
    print(f"\n✓ 新模板校验通过")
    print(f"  路径: {NEW_TEMPLATE_PATH}")
    print(f"  数据行: {len(df_d)} (四级={n_l4} × 指标={n_metric})")
    print(f"  月份列: {n_month}")
    return True


# ============================================================
# 复用旧流程的 runner
# ============================================================
def run_script(script_name: str, sub_dir: str) -> bool:
    if sub_dir == "月数据处理":
        if "不递延" in script_name:
            base_path = "/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/不递延变动"
        else:
            base_path = "/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/递延变动"
        script_path = os.path.join(base_path, script_name)
    elif sub_dir == "版本对比":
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
        env["LX_FORECAST_NEW_MODE"] = "1"
        env.setdefault("LX_FORECAST_START_MONTH", NEW_MODE_START_MONTH)
        result = subprocess.run(["python3", script_path], check=True, env=env)
        if result.returncode == 0:
            print(f"{script_name} 执行成功")
            time.sleep(1)
            return True
    except subprocess.CalledProcessError as e:
        print(f"{script_name} 执行失败: {e}")
        return False
    return False


def process_directory(dir_name: str) -> bool:
    print(f"\n开始执行 {dir_name} 目录下的脚本")
    for script in SCRIPT_ORDER[dir_name]:
        if not run_script(script, dir_name):
            print(f"脚本执行中断: {script}")
            return False
    print(f"{dir_name} 目录下的所有脚本执行完成")
    return True


def main():
    if not precheck_new_template():
        sys.exit(1)

    directories = ["月数据处理", "不递延", "递延", "处理樱琪格式", "版本对比"]
    for dir_name in directories:
        if not process_directory(dir_name):
            return
    print("\n所有脚本执行完成 (新模式)")

    # 末尾挂月度预测校验 (不阻塞, 仅打印告警 + 写报告)
    print("\n" + "=" * 60)
    print("跑月度预测产物校验")
    print("=" * 60)
    env = os.environ.copy()
    env["LX_FORECAST_NEW_MODE"] = "1"
    env.setdefault("LX_FORECAST_START_MONTH", NEW_MODE_START_MONTH)
    subprocess.run(['python3',
                    '/Users/yuqingchen/Desktop/LX系统化/脚本/数据验证/月度预测校验.py'],
                   check=False, env=env)


if __name__ == "__main__":
    main()
