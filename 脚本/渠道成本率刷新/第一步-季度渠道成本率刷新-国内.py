"""
季度渠道成本率刷新 · 国内
-----------------------------------
从"分游戏渠道费比例-国内自研"季度文件中提取分渠道的不含税收入与渠道成本率，
输出到 /输出中间数据/渠道成本率刷新/ 目录，文件名带运行日期。
"""

from __future__ import annotations

import os
import glob
from datetime import date

import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter

# ================= 配置区域 =================
INPUT_DIR = '/Users/yuqingchen/Desktop/LX系统化/输入/季度渠道成本率'
OUTPUT_DIR = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/渠道成本率刷新'
FILE_PATTERN = '*分游戏渠道费比例-国内自研*.xlsx'

# 映射表: 用于"国内渠道 → 平台"人工覆盖
MAPPING_FILE = '/Users/yuqingchen/Desktop/LX系统化/输入/季度渠道成本率/mapping-季度成本率刷新.xlsx'
MAPPING_SHEET_CHANNEL = '国内渠道平台覆盖'

REGION_LABEL = '国内'
# 目标 Sheet: 名称包含"分渠道"的那个 (例如 "2.国内渠道费率-分渠道")
TARGET_SHEET_KEYWORD = '分渠道'
MAX_HEADER_SCAN_ROWS = 15
MAX_HEADER_SCAN_COLS = 40

# 兜底规则: 当"支付渠道"值不在映射表里时, 用下面这些内置规则自动推断平台
FALLBACK_PLATFORM_EXACT = {
    'IOS': 'ios', 'App store': 'ios', 'AppStore': 'ios', 'Apple': 'ios',
    '华为-鸿蒙': 'harmonyos', '鸿蒙': 'harmonyos',
    'wegame': 'windows', 'WeGame': 'windows', '蒸汽': 'windows', 'Steam': 'windows',
    '微信小程序': 'web',
}
DEFAULT_PLATFORM = 'android'


def load_channel_platform_map() -> dict:
    """读取映射表中的 国内渠道 → 平台 覆盖, 找不到就返回空 dict"""
    if not os.path.exists(MAPPING_FILE):
        print(f"⚠ 未找到映射表: {MAPPING_FILE}, 平台将全部走内置自动推断")
        return {}
    try:
        df = pd.read_excel(MAPPING_FILE, sheet_name=MAPPING_SHEET_CHANNEL)
    except Exception as e:
        print(f"⚠ 读取映射表 [{MAPPING_SHEET_CHANNEL}] 失败: {e}, 平台将全部走内置自动推断")
        return {}

    col_ch = next((c for c in df.columns if '渠道' in str(c)), None)
    col_pl = next((c for c in df.columns if '平台' in str(c)), None)
    if col_ch is None or col_pl is None:
        print(f"⚠ 映射表 [{MAPPING_SHEET_CHANNEL}] 缺少 '渠道/平台' 列, 跳过")
        return {}

    out = {}
    for _, row in df.iterrows():
        ch = row[col_ch]
        pl = row[col_pl]
        if pd.isna(ch) or pd.isna(pl) or str(pl).strip() == '':
            continue
        out[str(ch).strip()] = str(pl).strip()

    if out:
        print(f"✓ 已加载映射表 [{MAPPING_SHEET_CHANNEL}], 覆盖 {len(out)} 条")
    return out


# 映射表在脚本启动时加载一次
_CHANNEL_TO_PLATFORM = load_channel_platform_map()


def infer_platform(channel: object) -> str:
    """先查映射表, 未命中再走兜底规则"""
    if channel in (None, ''):
        return ''
    text = str(channel).strip()

    if text in _CHANNEL_TO_PLATFORM:
        return _CHANNEL_TO_PLATFORM[text]
    for k, v in _CHANNEL_TO_PLATFORM.items():
        if k.lower() == text.lower():
            return v

    if text in FALLBACK_PLATFORM_EXACT:
        return FALLBACK_PLATFORM_EXACT[text]
    low = text.lower()
    for k, v in FALLBACK_PLATFORM_EXACT.items():
        if k.lower() == low:
            return v
    if 'ios' in low or 'apple' in low or 'app store' in low or 'appstore' in low:
        return 'ios'
    if '鸿蒙' in text or 'harmony' in low:
        return 'harmonyos'
    if 'wegame' in low or '蒸汽' in text or 'steam' in low:
        return 'windows'
    if '小程序' in text:
        return 'web'
    return DEFAULT_PLATFORM
# ============================================


def col_letter(idx_1based: int) -> str:
    """1-based 列索引 → Excel 列字母"""
    return get_column_letter(idx_1based)


def locate_header(ws) -> dict | None:
    """
    在工作表前若干行中定位包含"期间/游戏/支付渠道"的表头行，
    返回 {header_row, col_map}；找不到返回 None。
    col_map 把标准字段名映射到 1-based 列索引。
    """
    # 国内源表固定用 J=分成基数 作收入, K=渠道分成比例 作渠道成本率
    required_any = {
        '期间':       ['期间'],
        '游戏':       ['游戏'],
        '包版本':     ['包版本'],
        '渠道':       ['支付渠道', '渠道'],
        '不含税收入': ['分成基数'],
        '渠道成本率': ['渠道分成比例'],
    }

    scan_rows = min(ws.max_row, MAX_HEADER_SCAN_ROWS)
    scan_cols = min(ws.max_column, MAX_HEADER_SCAN_COLS)

    for r in range(1, scan_rows + 1):
        row_vals = {c: ws.cell(row=r, column=c).value for c in range(1, scan_cols + 1)}
        normalized = {c: str(v).strip() if v is not None else '' for c, v in row_vals.items()}

        col_map = {}
        for field, candidates in required_any.items():
            for c, text in normalized.items():
                if any(cand == text for cand in candidates):
                    col_map[field] = c
                    break

        # 必须同时出现"期间+游戏+渠道"才认定是表头
        if all(k in col_map for k in ('期间', '游戏', '渠道')):
            return {'header_row': r, 'col_map': col_map}

    return None


def extract_from_sheet(ws, sheet_name: str, filename: str) -> list[dict]:
    """从单个工作表中抽取数据行"""
    loc = locate_header(ws)
    if not loc:
        return []

    header_row = loc['header_row']
    col_map = loc['col_map']
    records: list[dict] = []

    for r in range(header_row + 1, ws.max_row + 1):
        period = ws.cell(row=r, column=col_map['期间']).value
        game = ws.cell(row=r, column=col_map['游戏']).value

        # 跳过空行或重复表头
        if period in (None, '', '期间') or game in (None, ''):
            continue

        channel = ws.cell(row=r, column=col_map['渠道']).value
        pack = ws.cell(row=r, column=col_map['包版本']).value if '包版本' in col_map else None

        rev_col = col_map.get('不含税收入')
        rate_col = col_map.get('渠道成本率')

        rev_val = ws.cell(row=r, column=rev_col).value if rev_col else None
        rate_val = ws.cell(row=r, column=rate_col).value if rate_col else None

        # 收入与成本率都为空，视为无效行
        if rev_val in (None, '') and rate_val in (None, ''):
            continue

        channel_text = str(channel).strip() if channel is not None else ''
        records.append({
            '游戏':               str(game).strip(),
            '地区':               REGION_LABEL,
            '包版本':             str(pack).strip() if pack is not None else '',
            '平台':               infer_platform(channel_text),
            '渠道':               channel_text,
            '周期':               str(period).strip(),
            '不含税收入_数值':    rev_val,
            '不含税收入_单元格':  f"{col_letter(rev_col)}{r}" if rev_col else '',
            '渠道成本率_数值':    rate_val,
            '渠道成本率_单元格':  f"{col_letter(rate_col)}{r}" if rate_col else '',
            'Sheet':              sheet_name,
            '文件名':             filename,
        })

    return records


def process_file(file_path: str) -> list[dict]:
    filename = os.path.basename(file_path)
    print(f"\n正在处理: {filename}")

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
    except Exception as e:
        print(f"  -> 错误: 无法打开 {filename}: {e}")
        return []

    target_sheets = [sn for sn in wb.sheetnames if TARGET_SHEET_KEYWORD in sn]
    if not target_sheets:
        print(f"  -> 警告: 未找到包含 '{TARGET_SHEET_KEYWORD}' 的 Sheet, 跳过整个文件")
        return []

    all_records: list[dict] = []
    for sheet_name in target_sheets:
        ws = wb[sheet_name]
        rows = extract_from_sheet(ws, sheet_name, filename)
        if rows:
            print(f"  -> Sheet [{sheet_name}] 提取到 {len(rows)} 条")
            all_records.extend(rows)
        else:
            print(f"  -> Sheet [{sheet_name}] 未命中表头, 跳过")

    return all_records


def main() -> None:
    file_list = [
        fp for fp in glob.glob(os.path.join(INPUT_DIR, FILE_PATTERN))
        if not os.path.basename(fp).startswith('~$')
    ]
    if not file_list:
        print(f"在 {INPUT_DIR} 下未找到匹配 '{FILE_PATTERN}' 的文件")
        return

    print(f"发现 {len(file_list)} 个匹配文件，开始处理...")

    all_results: list[dict] = []
    for fp in file_list:
        all_results.extend(process_file(fp))

    if not all_results:
        print("\n未提取到任何有效数据，请检查源文件格式或匹配关键词。")
        return

    df = pd.DataFrame(all_results)
    # 把数值列强制转成数值, 源表中的 '#DIV/0!' 等错误字符串会变 NaN
    for col in ('不含税收入_数值', '渠道成本率_数值'):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    out_name = f"季度渠道成本率刷新-国内-{date.today().strftime('%Y%m%d')}.xlsx"
    out_path = os.path.join(OUTPUT_DIR, out_name)
    df.to_excel(out_path, index=False, engine='openpyxl')

    # 不带日期的 parquet, 供第三步稳定读取
    parquet_path = os.path.join(OUTPUT_DIR, '季度渠道成本率刷新-国内.parquet')
    df.to_parquet(parquet_path, index=False)

    print(f"\n✅ 成功提取 {len(df)} 条数据")
    print(f"   xlsx:    {out_path}")
    print(f"   parquet: {parquet_path}")


if __name__ == '__main__':
    main()
