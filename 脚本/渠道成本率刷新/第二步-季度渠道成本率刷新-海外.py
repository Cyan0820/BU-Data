"""
季度渠道成本率刷新 · 海外
-----------------------------------
从"分游戏渠道费比例-海外自研"季度文件中提取每个季度的不含税收入与渠道成本率。

源表结构要点:
  - 第 2 行标记列所属版本: "详版" / "简版"。只保留简版。
  - 第 4 行是周期, 例如 '2023.1-3'; 部分单元格为合并, 需要向左回溯。
  - 第 5 行是科目名; 严格匹配 '不含税收入/流水' 与 '渠道成本/不含税收入',
    排除 '差异1:...' 之类的衍生列。
  - 每个季度在简版下可能出现两套:
      1) 原始: 收入/成本率/EBIT%/check (4 列, 成本率列第 4 行为空)
      2) 下季度回款完刷新: 收入/成本率 (2 列, 成本率列第 4 行写着'下季度回款完刷新...')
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
FILE_PATTERN = '*分游戏渠道费比例-海外自研*.xlsx'

VERSION_TAG_ROW = 2
PERIOD_ROW = 4
HEADER_ROW = 5
DATA_START_ROW = 6

VERSION_KEEP = '简版'

HEADER_REVENUE = '不含税收入/流水'
HEADER_RATE = '渠道成本/不含税收入'

REGIONS = [
    '港澳东南亚', '韩国', '日本', '台湾', '泰国', '越南',
    '印尼', '马来西亚', '菲律宾', '新加坡',
]
# ============================================


def col_letter(idx_1based: int) -> str:
    return get_column_letter(idx_1based)


def parse_game_region(raw: object) -> tuple[str, str]:
    """拆分形如 'S3G港澳东南亚' 的游戏+地区串"""
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return '', ''
    text = str(raw).strip()
    for r in REGIONS:
        if text.endswith(r):
            return text[:-len(r)].strip(), r
    return text, ''


def _cell_text(ws, r: int, c: int) -> str:
    v = ws.cell(row=r, column=c).value
    return str(v).strip() if v not in (None, '') else ''


def _period_with_fallback(ws, col: int) -> str:
    """周期在第 4 行，若当前列为空则向左回溯到合并区起点"""
    for c in range(col, 0, -1):
        v = ws.cell(row=PERIOD_ROW, column=c).value
        if v not in (None, ''):
            return str(v).strip()
    return ''


def find_simple_blocks(ws) -> list[dict]:
    """
    扫描所有简版列, 找到每个 (收入列, 成本率列, 周期, 口径) 块。
    成本率列规定为紧挨其右的、简版的、科目为"渠道成本/不含税收入"的列。
    """
    blocks: list[dict] = []
    max_col = ws.max_column

    for c in range(1, max_col + 1):
        if _cell_text(ws, VERSION_TAG_ROW, c) != VERSION_KEEP:
            continue
        if _cell_text(ws, HEADER_ROW, c) != HEADER_REVENUE:
            continue

        rate_col = None
        next_c = c + 1
        if (next_c <= max_col
                and _cell_text(ws, VERSION_TAG_ROW, next_c) == VERSION_KEEP
                and _cell_text(ws, HEADER_ROW, next_c) == HEADER_RATE):
            rate_col = next_c

        if rate_col is None:
            continue

        period = _period_with_fallback(ws, c)
        rate_tag = _cell_text(ws, PERIOD_ROW, rate_col)
        if rate_tag.startswith('下季度'):
            scheme = '下季度回款完刷新'
        else:
            scheme = '原始'

        blocks.append({
            'rev_col': c,
            'rate_col': rate_col,
            'period': period,
            'scheme': scheme,
        })

    return blocks


def process_sheet(ws, sheet_name: str, filename: str) -> list[dict]:
    # 简单校验一下关键行上存在目标表头, 没有就跳过
    headers_in_row5 = {
        _cell_text(ws, HEADER_ROW, c)
        for c in range(1, min(ws.max_column, 400) + 1)
    }
    if HEADER_REVENUE not in headers_in_row5:
        return []

    blocks = find_simple_blocks(ws)
    if not blocks:
        return []

    periods_uniq = sorted({b['period'] for b in blocks if b['period']})
    print(f"  -> Sheet [{sheet_name}] 识别到 {len(blocks)} 个简版块, "
          f"覆盖 {len(periods_uniq)} 个季度")

    records: list[dict] = []
    for r in range(DATA_START_ROW, ws.max_row + 1):
        game_code = ws.cell(row=r, column=2).value   # B 列: 游戏代码, 已经是纯净值
        pack_ver = ws.cell(row=r, column=3).value    # C 列: 包版本 = 游戏 + 地区后缀
        platform = ws.cell(row=r, column=4).value
        channel = ws.cell(row=r, column=5).value

        if game_code in (None, '') and pack_ver in (None, '') and channel in (None, ''):
            continue

        game = str(game_code).strip() if game_code is not None else ''
        # 地区从包版本里去掉游戏前缀拿到
        if pack_ver is not None and game and str(pack_ver).startswith(game):
            region = str(pack_ver)[len(game):].strip()
        else:
            _, region = parse_game_region(pack_ver)

        for blk in blocks:
            rev_val = ws.cell(row=r, column=blk['rev_col']).value
            rate_val = ws.cell(row=r, column=blk['rate_col']).value
            if rev_val in (None, '') and rate_val in (None, ''):
                continue

            records.append({
                '游戏':              game,
                '地区':              region,
                '平台':              str(platform).strip() if platform is not None else '',
                '渠道':              str(channel).strip() if channel is not None else '',
                '周期':              blk['period'],
                '口径':              blk['scheme'],
                '不含税收入_数值':   rev_val,
                '不含税收入_单元格': f"{col_letter(blk['rev_col'])}{r}",
                '渠道成本率_数值':   rate_val,
                '渠道成本率_单元格': f"{col_letter(blk['rate_col'])}{r}",
                'Sheet':             sheet_name,
                '文件名':            filename,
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

    all_records: list[dict] = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = process_sheet(ws, sheet_name, filename)
        if rows:
            all_records.extend(rows)
        else:
            print(f"  -> Sheet [{sheet_name}] 未命中简版结构, 跳过")

    if not all_records:
        print(f"  -> 警告: 未在 {filename} 中提取到任何数据")
    return all_records


def main() -> None:
    file_list = [
        fp for fp in glob.glob(os.path.join(INPUT_DIR, FILE_PATTERN))
        if not os.path.basename(fp).startswith('~$')
    ]
    if not file_list:
        print(f"在 {INPUT_DIR} 下未找到匹配 '{FILE_PATTERN}' 的文件")
        return

    print(f"发现 {len(file_list)} 个匹配文件, 开始处理...")

    all_results: list[dict] = []
    for fp in file_list:
        all_results.extend(process_file(fp))

    if not all_results:
        print("\n未提取到任何有效数据, 请检查源文件格式或匹配关键词。")
        return

    df = pd.DataFrame(all_results)
    # 把数值列强制转成数值, 源表中的 '#DIV/0!' 等错误字符串会变 NaN
    for col in ('不含税收入_数值', '渠道成本率_数值'):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    out_name = f"季度渠道成本率刷新-海外-{date.today().strftime('%Y%m%d')}.xlsx"
    out_path = os.path.join(OUTPUT_DIR, out_name)
    df.to_excel(out_path, index=False, engine='openpyxl')

    # 不带日期的 parquet, 供第三步稳定读取
    parquet_path = os.path.join(OUTPUT_DIR, '季度渠道成本率刷新-海外.parquet')
    df.to_parquet(parquet_path, index=False)

    print(f"\n✅ 成功提取 {len(df)} 条数据")
    print(f"   xlsx:    {out_path}")
    print(f"   parquet: {parquet_path}")


if __name__ == '__main__':
    main()
