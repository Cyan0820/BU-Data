"""
季度渠道成本率刷新 · 第四步  刷新 handle-渠道成本率.xlsx 的「已刷新」sheet
------------------------------------------
读第三步输出: 第三步-季度渠道成本率合并.xlsx
将季度下移一季（如 2026Q1 → 2026Q2，2025Q4 → 2026Q1）
对「已刷新」sheet 逐行匹配：
  - 命中 → 更新实收率、渠道成本率，刷新标识 = "已刷新"
  - 未命中 → 刷新标识 = "未匹配到"
  - shifted 有但「已刷新」里缺的新季度行 → 补在末尾

匹配规则：
  - CN 地区：三级游戏名称 + 地区 + 年份 + 季度 + 平台 + 渠道
  - 非CN地区：三级游戏名称 + 地区 + 年份 + 季度 + 渠道（平台不参与）
"""

from __future__ import annotations
import os
from datetime import date
import pandas as pd

# ===== 配置 =====
REFRESH_DIR        = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/渠道成本率刷新'
INPUT_MERGED       = os.path.join(REFRESH_DIR, '第三步-季度渠道成本率合并.xlsx')
INPUT_EXCEL_STABLE   = os.path.join(REFRESH_DIR, '第四步-季度渠道成本率刷新.xlsx')
_today             = date.today().strftime('%Y%m%d')
OUTPUT_EXCEL_DATED  = os.path.join(REFRESH_DIR, f'第四步-季度渠道成本率刷新_{_today}.xlsx')
CHANNEL_ALIAS_FILE = '/Users/yuqingchen/Desktop/LX系统化/输入/季度渠道成本率/渠道名称mapping.xlsx'
TARGET_SHEET       = '已刷新'
MARKER_COL         = '刷新标识'

CN_KEY        = ['三级游戏名称', '地区', '年份', '季度', '平台', '渠道']
CN_IOS_KEY    = ['三级游戏名称', '地区', '年份', '季度', '平台']   # iOS 只匹配平台，不匹配渠道
NON_CN_KEY    = ['三级游戏名称', '地区', '年份', '季度', '渠道']
RATE_COLS     = ['实收率', '渠道成本率']

# ================


def shift_quarter(year: int, quarter: int) -> tuple[int, int]:
    """季度下移一季：Q4 → 下一年 Q1"""
    return (year + 1, 1) if quarter == 4 else (year, quarter + 1)


def norm_str(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    for col in cols:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.lower().replace({'nan': '', '<na>': ''})
    return df


def load_channel_aliases() -> dict[str, str]:
    """从 Excel 读取渠道名称映射表"""
    if not os.path.exists(CHANNEL_ALIAS_FILE):
        print(f'  ⚠ 渠道映射文件不存在，跳过别名替换: {CHANNEL_ALIAS_FILE}')
        return {}
    df = pd.read_excel(CHANNEL_ALIAS_FILE, engine='openpyxl')
    target_col = '核算渠道名' if '核算渠道名' in df.columns else '标准渠道名'
    aliases = dict(zip(df['原始渠道名'].astype(str).str.strip().str.lower(),
                       df[target_col].astype(str).str.strip()))
    print(f'  已加载渠道映射 {len(aliases)} 条')
    return aliases


def apply_channel_aliases(df: pd.DataFrame, aliases: dict[str, str]) -> pd.DataFrame:
    """将渠道列中的别名替换为标准名称（小写化之后调用）"""
    if '渠道' in df.columns and aliases:
        df['渠道'] = df['渠道'].replace(aliases)
    return df


def build_update_map(shifted: pd.DataFrame, key_cols: list[str]) -> pd.DataFrame:
    """从 shifted 中提取匹配键 + 新费率，去重"""
    valid = [c for c in key_cols if c in shifted.columns]
    return (
        shifted[valid + RATE_COLS]
        .rename(columns={'实收率': '_新实收率', '渠道成本率': '_新渠道成本率'})
        .drop_duplicates(subset=valid)
    )


def update_block(block: pd.DataFrame, update_map: pd.DataFrame, key_cols: list[str]) -> pd.DataFrame:
    """两步 join：先用原始小写名匹配，匹配不上的行再用 alias 名兜底。
    base 侧保留原始渠道/平台值不变。"""

    def _do_join(blk: pd.DataFrame, channel_key: str) -> pd.DataFrame:
        def _to_key(c):
            if c == '渠道': return channel_key
            if c == '平台': return '_平台_key'
            return c
        rename_map = {c: _to_key(c) for c in key_cols if c != _to_key(c) and c in update_map.columns}
        um = update_map.rename(columns=rename_map)
        valid = [_to_key(c) for c in key_cols if _to_key(c) in blk.columns and _to_key(c) in um.columns]
        return blk.reset_index(drop=True).merge(um, on=valid, how='left')

    # 第一步：原始小写名
    merged1 = _do_join(block, '_渠道_key')
    hit1 = merged1['_新实收率'].notna() | merged1['_新渠道成本率'].notna()

    # 第二步：alias 名兜底（仅对第一步未命中的行）
    if (~hit1).any() and '_渠道_key_alias' in block.columns:
        miss_pos = merged1.index[~hit1].tolist()
        block_reset = block.reset_index(drop=True)
        merged2 = _do_join(block_reset.iloc[miss_pos], '_渠道_key_alias')
        hit2 = merged2['_新实收率'].notna() | merged2['_新渠道成本率'].notna()
        merged1.loc[miss_pos, '_新实收率']    = merged2['_新实收率'].values
        merged1.loc[miss_pos, '_新渠道成本率'] = merged2['_新渠道成本率'].values
        hit1 = merged1['_新实收率'].notna() | merged1['_新渠道成本率'].notna()

    # 合并判断：只要 match 上就同时更新两个字段
    hit1 = merged1['_新实收率'].notna() | merged1['_新渠道成本率'].notna()
    merged1.loc[hit1, ['实收率', '渠道成本率']] = merged1.loc[hit1, ['_新实收率', '_新渠道成本率']].values
    merged1[MARKER_COL] = '未匹配到'
    merged1.loc[hit1, MARKER_COL] = '已刷新'
    return merged1.drop(columns=['_新实收率', '_新渠道成本率'])


def main() -> None:
    # 1. 读取第三步合并结果
    if not os.path.exists(INPUT_MERGED):
        raise FileNotFoundError(f'缺少第三步输出: {INPUT_MERGED}')
    aliases = load_channel_aliases()

    print(f'读取合并结果: {os.path.basename(INPUT_MERGED)}')
    shifted = pd.read_excel(INPUT_MERGED, engine='openpyxl')
    # shifted 只做大小写归一化，不做别名替换（别名只用于 base 侧匹配 key，不改 shifted 自身渠道名）
    shifted = norm_str(shifted, ['平台', '渠道'])
    for col in ['年份', '季度']:
        shifted[col] = pd.to_numeric(shifted[col], errors='coerce')

    # 季度下移
    shifted[['年份', '季度']] = shifted.apply(
        lambda r: pd.Series(shift_quarter(int(r['年份']), int(r['季度']))), axis=1
    )
    target_quarters = set(shifted[['年份', '季度']].drop_duplicates().itertuples(index=False, name=None))
    latest_quarter = max(target_quarters)  # 只对最新季度补新增行
    print(f'  下移后目标季度: {sorted(target_quarters)}，共 {len(shifted)} 行')
    print(f'  新增只补最新季度: {latest_quarter}')

    # 2. 读取第四步 Excel 作为 base
    if not os.path.exists(INPUT_EXCEL_STABLE):
        raise FileNotFoundError(
            f'base 文件不存在: {INPUT_EXCEL_STABLE}\n'
            f'首次运行请先放置初始版本。'
        )
    base = pd.read_excel(INPUT_EXCEL_STABLE, engine='openpyxl')
    print(f'  读取 base (excel): {os.path.basename(INPUT_EXCEL_STABLE)}')
    base = base.loc[:, ~base.columns.str.contains('^Unnamed')]

    # 修复历史数据中年份/季度/地区三列错位的行（年份存了地区码，季度存了年份，地区存了季度）
    if '年份' in base.columns and '季度' in base.columns and '地区' in base.columns:
        bad = pd.to_numeric(base['年份'], errors='coerce').isna() & base['年份'].notna()
        if bad.any():
            print(f'  ⚠ 发现 {bad.sum()} 行年份/季度/地区错位，自动修复')
            base.loc[bad, ['年份', '季度', '地区']] = base.loc[bad, ['季度', '地区', '年份']].values

    for col in ['年份', '季度']:
        if col in base.columns:
            base[col] = pd.to_numeric(base[col], errors='coerce')
    base[MARKER_COL] = ''

    # 用于匹配的临时列（不覆盖原始值）:
    #   _渠道_key       = 纯小写原始名（第一优先）
    #   _渠道_key_alias = 小写 + alias 替换（兜底）
    base['_渠道_key']       = base['渠道'].astype(str).str.strip().str.lower().replace({'nan': '', '<na>': ''})
    base['_渠道_key_alias'] = base['_渠道_key'].replace(aliases) if aliases else base['_渠道_key']
    base['_平台_key']       = base['平台'].astype(str).str.strip().str.lower() if '平台' in base.columns else ''
    print(f'  base 共 {len(base)} 行')

    # 3. 分三块匹配：CN非iOS / CN iOS / 非CN
    cn_mask      = base['地区'].astype(str).str.upper() == 'CN'
    ios_mask     = base['平台'].astype(str).str.lower() == 'ios'
    cn_ios_base  = base[cn_mask & ios_mask].copy()
    cn_other_base = base[cn_mask & ~ios_mask].copy()
    ov_base      = base[~cn_mask].copy()

    shifted_cn = shifted[shifted['地区'].astype(str).str.upper() == 'CN']
    shifted_ov = shifted[shifted['地区'].astype(str).str.upper() != 'CN']

    cn_ios_upd   = build_update_map(shifted_cn[shifted_cn['平台'].astype(str).str.lower() == 'ios'], CN_IOS_KEY)
    cn_other_upd = build_update_map(shifted_cn[shifted_cn['平台'].astype(str).str.lower() != 'ios'], CN_KEY)
    ov_upd       = build_update_map(shifted_ov, NON_CN_KEY)

    cn_ios_result   = update_block(cn_ios_base, cn_ios_upd, CN_IOS_KEY)
    cn_other_result = update_block(cn_other_base, cn_other_upd, CN_KEY)
    ov_result       = update_block(ov_base, ov_upd, NON_CN_KEY)

    result = pd.concat([cn_ios_result, cn_other_result, ov_result], ignore_index=True)
    n_hit   = (result[MARKER_COL] == '已刷新').sum()
    n_miss  = (result[MARKER_COL] == '未匹配到').sum()
    print(f'  已刷新: {n_hit} 行  |  未匹配到: {n_miss} 行')

    # 4. 补充「已刷新」里缺失的新季度行
    #    只补 shifted 里属于 target_quarters 且 base 里完全没有的组合

    def anti_join(shifted_part: pd.DataFrame, base_part: pd.DataFrame, key_cols: list[str]) -> pd.DataFrame:
        """两步 anti-join：先用原始 key 排除，再用 alias key 排除，两步都没命中的才算新增。"""
        def _existing(channel_key: str) -> pd.DataFrame:
            def _to_key(c):
                if c == '渠道': return channel_key
                if c == '平台': return '_平台_key'
                return c
            b_cols = [_to_key(c) for c in key_cols if _to_key(c) in base_part.columns]
            rename_map = {_to_key(c): c for c in key_cols if _to_key(c) != c}
            return base_part[b_cols].drop_duplicates().rename(columns=rename_map)

        s_cols = [c for c in key_cols if c in shifted_part.columns]

        # 第一步：原始 key
        ex1 = _existing('_渠道_key').assign(_exists=True)
        valid1 = [c for c in s_cols if c in ex1.columns]
        m1 = shifted_part.merge(ex1, on=valid1, how='left')
        truly_new = m1[m1['_exists'].isna()].drop(columns=['_exists'])

        # 第二步：alias key 再次过滤
        if '_渠道_key_alias' in base_part.columns and len(truly_new):
            ex2 = _existing('_渠道_key_alias').assign(_exists=True)
            valid2 = [c for c in s_cols if c in ex2.columns]
            m2 = truly_new.merge(ex2, on=valid2, how='left')
            truly_new = m2[m2['_exists'].isna()].drop(columns=['_exists'])

        truly_new = truly_new[
            (truly_new['年份'] == latest_quarter[0]) & (truly_new['季度'] == latest_quarter[1])
        ]
        return truly_new

    cn_ios_new = anti_join(
        shifted_cn[shifted_cn['平台'].astype(str).str.lower() == 'ios'],
        base[cn_mask & ios_mask],
        CN_IOS_KEY
    )
    cn_other_new = anti_join(
        shifted_cn[shifted_cn['平台'].astype(str).str.lower() != 'ios'],
        base[cn_mask & ~ios_mask],
        CN_KEY
    )
    ov_new = anti_join(shifted_ov, base[~cn_mask], NON_CN_KEY)
    new_rows = pd.concat([cn_ios_new, cn_other_new, ov_new], ignore_index=True)
    new_rows[MARKER_COL] = '新增'
    print(f'  新增补行: {len(new_rows)} 行')

    final_all = pd.concat([result, new_rows], ignore_index=True)

    # 删除匹配用的临时 key 列
    for tmp in ['_渠道_key', '_渠道_key_alias', '_平台_key']:
        if tmp in final_all.columns:
            final_all = final_all.drop(columns=[tmp])

    # 只保留最新季度的行输出
    final = final_all[
        (final_all['年份'] == latest_quarter[0]) & (final_all['季度'] == latest_quarter[1])
    ].reset_index(drop=True)

    # 统一渠道列大小写（仅转小写，不替换别名）
    if '渠道' in final.columns:
        final['渠道'] = final['渠道'].astype(str).str.strip().str.lower().replace({'nan': '', '<na>': ''})

    # 5. 输出：存档（带日期）和 base（不带日期）均保存全部历史季度
    os.makedirs(REFRESH_DIR, exist_ok=True)
    final_all_clean = final_all.drop(
        columns=[c for c in ['_渠道_key', '_渠道_key_alias', '_平台_key'] if c in final_all.columns]
    )
    final_all_clean.to_excel(OUTPUT_EXCEL_DATED, index=False, engine='openpyxl')
    final_all_clean.to_excel(INPUT_EXCEL_STABLE, index=False, engine='openpyxl')
    print(f'✅ Excel(存档): {OUTPUT_EXCEL_DATED}  ({len(final_all_clean)} 行，全历史)')
    print(f'   Excel(base): {INPUT_EXCEL_STABLE}  ({len(final_all_clean)} 行，全历史)')

    n_hit_out  = (final_all_clean[MARKER_COL] == '已刷新').sum()
    n_miss_out = (final_all_clean[MARKER_COL] == '未匹配到').sum()
    n_new_out  = (final_all_clean[MARKER_COL] == '新增').sum()
    print(f'\n✅ 完成，共 {len(final_all_clean)} 行（最新季度 {latest_quarter}，新增 {len(new_rows)} 行）')
    print(f'   已刷新: {n_hit_out}  |  未匹配到: {n_miss_out}  |  新增: {n_new_out}')


if __name__ == '__main__':
    main()
