"""
季度渠道成本率刷新 · 第三步  合并 + mapping
------------------------------------------
读前两步稳定的 parquet:
  - 季度渠道成本率刷新-国内.parquet
  - 季度渠道成本率刷新-海外.parquet

按 mapping-季度成本率刷新.xlsx 做维度翻译:
  · 国内: 源"包版本" -> 三级游戏名称 (匹配不到直接删行)
  · 海外: 源(游戏, 地区) -> 三级游戏名称 + 地区代码 (匹配不到直接删行)
  · 海外同一 (游戏,地区,平台,渠道,周期) 若存在"下季度回款完刷新",
    则丢弃"原始"。

输出 日数据-第二步-渠道成本率-YYYYMMDD.xlsx
"""

from __future__ import annotations

import os
import glob
import re
from datetime import date

import pandas as pd

# ================= 配置区域 =================
REFRESH_DIR = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/渠道成本率刷新'
MAPPING_FILE = '/Users/yuqingchen/Desktop/LX系统化/输入/季度渠道成本率/mapping-季度成本率刷新.xlsx'

INPUT_CN_PARQUET = '季度渠道成本率刷新-国内.parquet'
INPUT_OV_PARQUET = '季度渠道成本率刷新-海外.parquet'

OUTPUT_DIR = REFRESH_DIR
OUTPUT_NAME = '第三步-季度渠道成本率合并.xlsx'

MAPPING_SHEET_OV = '海外游戏地区映射'
MAPPING_SHEET_CN = '国内游戏映射'

# 这些渠道的 '渠道成本率' 一律置 0
ZERO_RATE_CHANNELS = {'灵犀官网', 'taptap'}

# 目标表的列顺序
TARGET_COLS = [
    '三级游戏名称', '地区', '年份', '季度', '平台', '渠道',
    '实收率', '渠道成本率',
]

# 海外同一维度下, 优先保留的口径 (其它口径删掉)
OV_PREFER_SCHEME = '下季度回款完刷新'
# ============================================


def _pq_path(name: str) -> str:
    p = os.path.join(REFRESH_DIR, name)
    if not os.path.exists(p):
        raise FileNotFoundError(f"缺少前一步输出: {p}")
    return p


# ---------------- 周期解析 ----------------
_CN_PATTERN = re.compile(r'(\d{4})\s*Q\s*(\d)', re.IGNORECASE)
_OV_PATTERN = re.compile(r'(\d{4})[\.\-](\d{1,2})\s*-\s*(\d{1,2})')


def parse_period_cn(period: object) -> tuple[int | None, int | None]:
    """e.g. '2025Q4' -> (2025, 4)"""
    if period in (None, ''):
        return None, None
    m = _CN_PATTERN.search(str(period))
    if not m:
        return None, None
    return int(m.group(1)), int(m.group(2))


def parse_period_ov(period: object) -> tuple[int | None, int | None]:
    """e.g. '2025.4-6' -> (2025, 2); '2026.01-03' -> (2026, 1)"""
    if period in (None, ''):
        return None, None
    m = _OV_PATTERN.search(str(period))
    if not m:
        return None, None
    year = int(m.group(1))
    mo = int(m.group(2))
    quarter = (mo - 1) // 3 + 1
    return year, quarter


# ---------------- 工具 ----------------
def _fmt_int(v: object) -> str:
    if v in (None, '') or (isinstance(v, float) and pd.isna(v)):
        return ''
    try:
        return str(int(v))
    except (TypeError, ValueError):
        return str(v).strip()


def _fmt_txt(v: object) -> str:
    if v in (None, '') or (isinstance(v, float) and pd.isna(v)):
        return ''
    return str(v).strip().replace('nan', '').replace('<NA>', '')


# ---------------- mapping 读取 ----------------
def load_cn_mapping() -> dict[str, str]:
    """读取 国内游戏映射, 返回 {源包版本: 三级游戏名称}; 值为空则视为未映射"""
    df = pd.read_excel(MAPPING_FILE, sheet_name=MAPPING_SHEET_CN)
    df.columns = [str(c).strip() for c in df.columns]
    need = ['源包版本', '三级游戏名称']
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise ValueError(f"mapping [{MAPPING_SHEET_CN}] 缺少列: {missing}")

    m: dict[str, str] = {}
    for _, r in df.iterrows():
        src = _fmt_txt(r['源包版本'])
        tgt = _fmt_txt(r['三级游戏名称'])
        if src:
            m[src] = tgt
    print(f"✓ 已加载映射表 [{MAPPING_SHEET_CN}], {len(m)} 条")
    return m


def load_ov_mapping() -> dict[tuple[str, str], dict[str, str]]:
    """读取 海外游戏地区映射, 返回 {(源游戏, 源地区): {'三级游戏名称':..., '地区代码':...}}"""
    df = pd.read_excel(MAPPING_FILE, sheet_name=MAPPING_SHEET_OV)
    df.columns = [str(c).strip() for c in df.columns]
    need = ['源游戏', '源地区', '三级游戏名称', '地区代码']
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise ValueError(f"mapping [{MAPPING_SHEET_OV}] 缺少列: {missing}")

    m: dict[tuple[str, str], dict[str, str]] = {}
    for _, r in df.iterrows():
        src_g = _fmt_txt(r['源游戏'])
        src_r = _fmt_txt(r['源地区'])
        m[(src_g, src_r)] = {
            '三级游戏名称': _fmt_txt(r['三级游戏名称']),
            '地区代码':     _fmt_txt(r['地区代码']),
        }
    print(f"✓ 已加载映射表 [{MAPPING_SHEET_OV}], {len(m)} 条")
    return m


# ---------------- 国内 转换 ----------------
def transform_cn(df: pd.DataFrame, mapping_cn: dict[str, str]) -> pd.DataFrame:
    rows = []
    bad_period = 0
    empty_pack = 0
    unmapped: dict[str, int] = {}

    for _, r in df.iterrows():
        src_pack = _fmt_txt(r.get('包版本'))
        if not src_pack:
            empty_pack += 1
            continue

        target_game = mapping_cn.get(src_pack, '')
        if not target_game:
            unmapped[src_pack] = unmapped.get(src_pack, 0) + 1
            continue

        year, quarter = parse_period_cn(r.get('周期'))
        if year is None:
            bad_period += 1
            continue

        rate_raw = r.get('渠道成本率_数值')
        rate = abs(rate_raw) if pd.notna(rate_raw) else None
        rows.append({
            '三级游戏名称': target_game,
            '地区':        'CN',
            '年份':        year,
            '季度':        quarter,
            '平台':        _fmt_txt(r.get('平台')) or 'android',
            '渠道':        _fmt_txt(r.get('渠道')),
            '实收率':      r.get('不含税收入_数值'),
            '渠道成本率':  rate,
        })

    if empty_pack:
        print(f"  ⚠ 国内: {empty_pack} 行 '包版本' 为空, 已删除")
    if bad_period:
        print(f"  ⚠ 国内: {bad_period} 行周期无法解析, 已删除")
    if unmapped:
        total_dropped = sum(unmapped.values())
        print(f"  ⚠ 国内: {len(unmapped)} 个 '包版本' 在 [{MAPPING_SHEET_CN}] 未映射, 共丢弃 {total_dropped} 行:")
        for k, v in sorted(unmapped.items()):
            print(f"       - {k!r} ({v} 行)")

    out = pd.DataFrame(rows)
    print(f"  国内转换完成: 输出 {len(out)} 条")
    return out


# ---------------- 海外 去重 + 转换 ----------------
def dedup_overseas(df: pd.DataFrame) -> pd.DataFrame:
    """同维度下若存在 '下季度回款完刷新' 则丢弃 '原始'"""
    key_cols = ['游戏', '地区', '平台', '渠道', '周期']
    has_refresh = (
        df[df['口径'] == OV_PREFER_SCHEME]
        .loc[:, key_cols]
        .drop_duplicates()
        .assign(_has_refresh=True)
    )
    merged = df.merge(has_refresh, on=key_cols, how='left')
    has_refresh_flag = merged['_has_refresh'].fillna(False).astype(bool)
    drop_mask = has_refresh_flag & (merged['口径'] != OV_PREFER_SCHEME)
    dropped = int(drop_mask.sum())
    kept = merged[~drop_mask].drop(columns=['_has_refresh']).reset_index(drop=True)
    print(f"  海外去重: 删除被 '{OV_PREFER_SCHEME}' 覆盖的原始行 {dropped} 条, 剩余 {len(kept)} 条")
    return kept


def transform_ov(df: pd.DataFrame, mapping: dict) -> pd.DataFrame:
    rows = []
    bad_period = 0
    unmapped: dict[tuple[str, str], int] = {}
    empty_target: dict[tuple[str, str], int] = {}
    missing_region_code: set[tuple[str, str]] = set()

    for _, r in df.iterrows():
        src_g = _fmt_txt(r.get('游戏'))
        src_r = _fmt_txt(r.get('地区'))
        look = mapping.get((src_g, src_r))

        if look is None:
            unmapped[(src_g, src_r)] = unmapped.get((src_g, src_r), 0) + 1
            continue

        target_game = look['三级游戏名称']
        if not target_game:
            empty_target[(src_g, src_r)] = empty_target.get((src_g, src_r), 0) + 1
            continue

        year, quarter = parse_period_ov(r.get('周期'))
        if year is None:
            bad_period += 1
            continue

        target_region = look['地区代码']
        if not target_region:
            missing_region_code.add((src_g, src_r))

        rate_raw = r.get('渠道成本率_数值')
        rate = abs(rate_raw) if pd.notna(rate_raw) else None

        rows.append({
            '三级游戏名称': target_game,
            '地区':         target_region,
            '年份':         year,
            '季度':         quarter,
            '平台':         _fmt_txt(r.get('平台')),
            '渠道':         _fmt_txt(r.get('渠道')),
            '实收率':       r.get('不含税收入_数值'),
            '渠道成本率':   rate,
        })

    if bad_period:
        print(f"  ⚠ 海外: {bad_period} 行周期无法解析, 已删除")
    if unmapped:
        total = sum(unmapped.values())
        print(f"  ⚠ 海外: {len(unmapped)} 个 (游戏,地区) 在 [{MAPPING_SHEET_OV}] 未找到, 共丢弃 {total} 行:")
        for (g, reg), c in sorted(unmapped.items()):
            print(f"       - ({g!r}, {reg!r}) ({c} 行)")
    if empty_target:
        total = sum(empty_target.values())
        print(f"  ⚠ 海外: {len(empty_target)} 个 (游戏,地区) 在 [{MAPPING_SHEET_OV}] 的 '三级游戏名称' 为空, 共丢弃 {total} 行:")
        for (g, reg), c in sorted(empty_target.items()):
            print(f"       - ({g!r}, {reg!r}) ({c} 行)")
    if missing_region_code:
        print(f"  ⚠ 海外: {len(missing_region_code)} 个组合的 '地区代码' 为空 (已保留但地区列为空):")
        for g, reg in sorted(missing_region_code):
            print(f"       - ({g!r}, {reg!r})")

    out = pd.DataFrame(rows)
    print(f"  海外转换完成: 输出 {len(out)} 条")
    return out


# ---------------- 主流程 ----------------
def main() -> None:
    today = date.today().strftime('%Y%m%d')

    cn_file = _pq_path(INPUT_CN_PARQUET)
    ov_file = _pq_path(INPUT_OV_PARQUET)
    print(f"读取国内: {os.path.basename(cn_file)}")
    print(f"读取海外: {os.path.basename(ov_file)}")

    cn_df = pd.read_parquet(cn_file)
    ov_df = pd.read_parquet(ov_file)

    print()
    mapping_cn = load_cn_mapping()
    mapping_ov = load_ov_mapping()

    print("\n--- 处理国内 ---")
    cn_out = transform_cn(cn_df, mapping_cn)

    print("\n--- 处理海外 ---")
    ov_df_deduped = dedup_overseas(ov_df)
    ov_out = transform_ov(ov_df_deduped, mapping_ov)

    print("\n--- 合并 ---")
    combined = pd.concat([cn_out, ov_out], ignore_index=True)
    if combined.empty:
        print("⚠ 合并结果为空, 终止。")
        return

    # 实收率和渠道成本率同时为空的行删除
    both_null = combined['实收率'].isna() & combined['渠道成本率'].isna()
    null_cnt = int(both_null.sum())
    if null_cnt:
        combined = combined[~both_null].reset_index(drop=True)
        print(f"  删除实收率+渠道成本率均为空的行 {null_cnt} 条")

    # 特定渠道的渠道成本率强制置 0
    zero_mask = combined['渠道'].astype(str).str.strip().isin(ZERO_RATE_CHANNELS)
    zero_cnt = int(zero_mask.sum())
    if zero_cnt:
        combined.loc[zero_mask, '渠道成本率'] = 0
        print(f"  将 {sorted(ZERO_RATE_CHANNELS)} 的渠道成本率置 0, 影响 {zero_cnt} 行")

    combined = combined[TARGET_COLS]

    # 统一平台、渠道为小写
    for col in ['平台', '渠道']:
        if col in combined.columns:
            combined[col] = combined[col].astype(str).str.strip().str.lower().replace({'nan': '', '<na>': ''})

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    out_path = os.path.join(OUTPUT_DIR, OUTPUT_NAME)
    combined.to_excel(out_path, index=False, engine='openpyxl')

    print(f"\n✅ 合并完成, 共 {len(combined)} 条 (国内 {len(cn_out)} + 海外 {len(ov_out)})")
    print(f"   已保存至: {out_path}")


if __name__ == '__main__':
    main()
