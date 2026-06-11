#!/usr/bin/env python3
"""
月度预测校验.py — LX 月度预测产出异常检测
============================================
在月度预测流水跑完后运行 (新模式或旧模式都适用), 把历次排查沉淀下来的几类
异常做成机器化校验, 一次性扫出问题点.

校验项 (R1-R8):
  R1. 模板标绿月份必须 step1 入账数值里有数据 (防"已关账但核算未发"空洞)
  R2. 第十一步关键科目按月连续 (流水/CP/IP/渠道/收入 不应有 NaN 月)
  R3. 月环比突变 (相邻月份金额变化 > MOM_TOL, 自动找数据空洞)
  R4. 符号校验 (流水/收入 应正; 买量/营销/CP/IP/渠道/手续费 应负)
  R5. 未匹配率 (第七/八/九步未匹配 xlsx 行数; 自动识别旧 run 残留)
  R6. 递延校验: 是否递延=是 → 检查递延率; 是否递延=否 → 检查递延前=递延后
  R7. [衔接] 模板标绿月份 流水/买量/营销 vs step1 入账数值同月合计 (容差 1%)
        ↳ 与「数据验证.py」(实际数侧) 互补: 验证标绿回填准确
  R8. [衔接] 第十一步标绿月份 流水/收入 vs step1 同月合计 (容差 1%)
        ↳ 验证实际数路径正常传递到产物末端

输出:
  - stdout: 分级摘要 (ERROR / WARN / INFO)
  - 报告: 桌面/LX月度预测校验报告_{YYYYMMDD}.xlsx
    - 摘要: 汇总 + 重点问题
    - 校验明细: 月份 / 游戏 / 科目 / 差异 / 建议
  - 退出码: 0 (有 WARN 也照常 exit 0, 不阻塞流程; ERROR 会让 stdout 醒目)
"""
from __future__ import annotations

import json
import os
import sys
from datetime import datetime
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


BASE_DIR = Path('/Users/yuqingchen/Desktop/LX系统化')
TPL_PATH = BASE_DIR / '输入/预测/月度预测流水_新格式.xlsx'
LEGACY_TPL = BASE_DIR / '输入/预测/月度预测流水.xlsx'
STEP1_PARQUET = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第一步-入账数值.parquet'
STEP7_XLSX = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx'
STEP8_UNMATCH = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第八步-未匹配.xlsx'
STEP9_UNMATCH = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第九步-未匹配.xlsx'
STEP7_UNMATCH = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第七步-未匹配比例的流水数据.xlsx'
STEP11_XLSX = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第十一步-当年数据.xlsx'
DEFERRED_RATE = BASE_DIR / '输出中间数据/处理月度预测/递延/月度预测-递延-第五步-月递延率.xlsx'
DEFERRED_STEP6 = BASE_DIR / '输出中间数据/处理月度预测/递延/月度预测-递延-第六步-当年数据.parquet'
MAPPING_XLSX = BASE_DIR / '输入/handle/初始参数/handle-mapping表.xlsx'
ACTUAL_SOURCE_DB = BASE_DIR / '输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb'
EXCHANGE_RATE_XLSX = BASE_DIR / '输入/handle/初始参数/handle-汇率.xlsx'

OUT_DIR = Path.home() / 'Desktop'
OUT_DIR.mkdir(parents=True, exist_ok=True)

ACTUAL_FILL_RGB = {'C6EFCE'}
MOM_TOL = 0.80          # 月环比突变阈值
MOM_BASE_MIN = 50_000_000  # 上月绝对值低于此值不报突变 (新游戏从 0 起步不算异常)
RATE_LOWER = 0.3        # 递延率合理下限
RATE_UPPER = 2.0        # 递延率合理上限
NON_DEFER_DIFF_TOL = 1.0  # 不递延游戏: 递延前/递延后允许的四舍五入差异
POSITIVE_METRICS = {'流水', '收入'}
NEGATIVE_METRICS = {'买量成本', '营销费用', 'CP成本', 'IP成本', '渠道成本', '手续费',
                    '客服&信息处理', '运维成本', '其他费用'}
RULE_NAMES = {
    'R1': '标绿月份检查',
    'R2': '第十一步月份/科目连续性',
    'R3': '月环比突变',
    'R4': '金额正负号',
    'R5': '预测比例未匹配',
    'R6': '递延率/不递延一致性',
    'R7': '模板实际数 vs 实际源',
    'R8': '第十一步实际数 vs 实际源',
}
LEVEL_NAMES = {
    'ERROR': '需要处理',
    'WARN': '需要关注',
    'INFO': '信息',
}
THIN = Side(border_style='thin', color='CCCCCC')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ============================================================
# 工具
# ============================================================
class Report:
    def __init__(self):
        self.errors = []
        self.warns = []
        self.infos = []
        self.rows = []

    def add(self, level, rule, msg, *, month='', game='', account='', sub_account='',
            current=None, compare=None, diff=None, pct=None, source='', suggestion=''):
        row = {
            '严重程度': LEVEL_NAMES.get(level, level),
            '检查项': RULE_NAMES.get(rule, rule),
            '月份': month,
            '游戏': game,
            '科目': account,
            '二级科目': sub_account,
            '当前值': current,
            '对比值': compare,
            '差异': diff,
            '差异比例': pct,
            '问题说明': msg,
            '来源': source,
            '建议': suggestion,
        }
        self.rows.append(row)
        if level == 'ERROR':
            self.errors.append((rule, msg))
        elif level == 'WARN':
            self.warns.append((rule, msg))
        else:
            self.infos.append((rule, msg))

    def err(self, rule, msg, **kwargs): self.add('ERROR', rule, msg, **kwargs)
    def warn(self, rule, msg, **kwargs): self.add('WARN', rule, msg, **kwargs)
    def info(self, rule, msg, **kwargs): self.add('INFO', rule, msg, **kwargs)

    def render_text(self) -> str:
        lines = [f"LX 月度预测校验报告 · 生成 {datetime.now():%Y-%m-%d %H:%M:%S}",
                 "=" * 60,
                 f"摘要: ERROR={len(self.errors)}  WARN={len(self.warns)}  INFO={len(self.infos)}",
                 "说明: 报告已按业务字段展开，重点看「月份 / 游戏 / 科目 / 问题说明 / 差异」。",
                 ""]
        for level, sym in (('需要处理', '❌'), ('需要关注', '⚠️ '), ('信息', 'ℹ️ ')):
            items = [r for r in self.rows if r['严重程度'] == level]
            if not items:
                continue
            lines.append(f"\n--- {level} ({len(items)}) ---")
            for r in items:
                parts = [f"{sym} {r['检查项']}"]
                if r['月份']:
                    parts.append(f"月份={r['月份']}")
                if r['游戏']:
                    parts.append(f"游戏={r['游戏']}")
                if r['科目']:
                    parts.append(f"科目={r['科目']}")
                if r['二级科目']:
                    parts.append(f"二级科目={r['二级科目']}")
                if r['差异'] is not None and pd.notna(r['差异']):
                    parts.append(f"差异={r['差异']:,.0f}")
                parts.append(f"问题={r['问题说明']}")
                if r['建议']:
                    parts.append(f"建议={r['建议']}")
                lines.append(" | ".join(parts))
        return "\n".join(lines)

    def to_dataframe(self) -> pd.DataFrame:
        cols = ['严重程度', '检查项', '月份', '游戏', '科目', '二级科目',
                '当前值', '对比值', '差异', '差异比例', '问题说明', '来源', '建议']
        return pd.DataFrame(self.rows, columns=cols)


def _parse_month(v):
    if pd.isna(v): return None
    if isinstance(v, pd.Timestamp): return pd.Timestamp(v.year, v.month, 1)
    if isinstance(v, (int, float)):
        try:
            ts = pd.Timestamp('1899-12-30') + pd.Timedelta(days=float(v))
            return pd.Timestamp(ts.year, ts.month, 1)
        except Exception: return None
    s = str(v).strip()
    if '年' in s and '月' in s:
        try:
            y = int(s.split('年')[0]); m = int(s.split('年')[1].replace('月', ''))
            return pd.Timestamp(y, m, 1)
        except Exception: return None
    ts = pd.to_datetime(s, errors='coerce')
    if pd.isna(ts): return None
    return pd.Timestamp(ts.year, ts.month, 1)


def _report_start_month():
    start_month = os.getenv('LX_FORECAST_START_MONTH', '').strip()
    if not start_month:
        return None
    try:
        return pd.to_datetime(start_month, format='%Y%m')
    except ValueError:
        return None


def _filter_report_months(df: pd.DataFrame, month_col='月份') -> pd.DataFrame:
    start_month = _report_start_month()
    if start_month is None or month_col not in df.columns:
        return df
    return df[df[month_col] >= start_month].copy()


def _load_defer_flag() -> pd.DataFrame:
    if not MAPPING_XLSX.exists():
        return pd.DataFrame(columns=['四级游戏名称', '是否递延'])
    df = pd.read_excel(MAPPING_XLSX, sheet_name='递延使用')
    return df[['四级游戏名称', '是否递延']].dropna(subset=['四级游戏名称']).drop_duplicates('四级游戏名称')


def _is_new_mode() -> bool:
    return os.getenv('LX_FORECAST_NEW_MODE') == '1'


def _derive_l4(row) -> str:
    l3 = '' if pd.isna(row.get('三级游戏名称')) else str(row.get('三级游戏名称')).strip()
    region = '' if pd.isna(row.get('地区')) else str(row.get('地区')).strip().upper()
    if l3 == 'X41Steam':
        return 'X41海外'
    if l3 == 'M2G港台':
        return 'M2G台湾' if region == 'TW' else 'M2G港澳'
    if l3 == 'StarG港台':
        return 'StarG台湾' if region == 'TW' else 'StarG港澳'
    return l3


def _actual_source_by_l4(months: set[str], metrics: set[str]) -> pd.DataFrame:
    """新模式实际数源: 展示报表第六步实际数, 推导四级并统一 CNY。"""
    if not ACTUAL_SOURCE_DB.exists() or not months:
        return pd.DataFrame(columns=['ym', '四级游戏名称', '入账科目', '金额'])

    month_list = sorted(months)
    metric_list = sorted(metrics)
    con = duckdb.connect(str(ACTUAL_SOURCE_DB), read_only=True)
    con.register('month_filter', pd.DataFrame({'ym': month_list}))
    con.register('metric_filter', pd.DataFrame({'metric': metric_list}))
    df = con.execute(
        """
        SELECT 日期, 一级游戏名称, 二级游戏名称, 三级游戏名称, 地区, 考核科目, 币种, 数值
        FROM data
        WHERE 数据类型 = '实际数'
          AND strftime(日期, '%Y-%m') IN (SELECT ym FROM month_filter)
          AND 考核科目 IN (SELECT metric FROM metric_filter)
        """
    ).fetchdf()
    con.close()
    if df.empty:
        return pd.DataFrame(columns=['ym', '四级游戏名称', '入账科目', '金额'])

    df['日期'] = pd.to_datetime(df['日期'])
    df['ym'] = df['日期'].dt.strftime('%Y-%m')
    df['四级游戏名称'] = df.apply(_derive_l4, axis=1)

    if EXCHANGE_RATE_XLSX.exists():
        rate = pd.read_excel(EXCHANGE_RATE_XLSX)
        rate['ym'] = pd.to_datetime(rate['月份']).dt.strftime('%Y-%m')
        df = df.merge(rate[['ym', '美元汇率']], on='ym', how='left')
        usd_mask = df['币种'].astype(str).str.upper().isin({'美元', 'USD'})
        df.loc[usd_mask, '数值'] = df.loc[usd_mask, '数值'] * df.loc[usd_mask, '美元汇率']

    df = df.rename(columns={'考核科目': '入账科目', '数值': '金额'})
    return df.groupby(['ym', '四级游戏名称', '入账科目'], as_index=False)['金额'].sum()


def _is_actual_fill(cell) -> bool:
    if cell.fill is None or cell.fill.fill_type != 'solid': return False
    rgb = getattr(cell.fill.fgColor, 'rgb', None)
    return isinstance(rgb, str) and rgb.upper()[-6:] in ACTUAL_FILL_RGB


def _step1_actual_months() -> set:
    if not STEP1_PARQUET.exists(): return set()
    df = pd.read_parquet(STEP1_PARQUET, columns=['入账月份'])
    out = set()
    for v in df['入账月份'].unique():
        ts = _parse_month(v)
        if ts is not None: out.add(ts.strftime('%Y-%m'))
    return out


def _template_green_months() -> set:
    """模板标绿月份 (列头或任一数据格标绿) → YYYY-MM 集合"""
    if not TPL_PATH.exists(): return set()
    wb = load_workbook(TPL_PATH, data_only=False)
    ws = wb['预测流水'] if '预测流水' in wb.sheetnames else wb.worksheets[0]
    out = set()
    for col_idx in range(1, ws.max_column + 1):
        ts = _parse_month(ws.cell(1, col_idx).value)
        if ts is None: continue
        green = _is_actual_fill(ws.cell(1, col_idx)) or any(
            _is_actual_fill(ws.cell(r, col_idx)) for r in range(2, ws.max_row + 1))
        if green: out.add(ts.strftime('%Y-%m'))
    return out


# ============================================================
# 校验规则
# ============================================================
def rule_R1_green_vs_step1(rpt: Report):
    """模板标绿月份必须有实际数来源；新模式用展示报表实际源，旧模式用step1"""
    if not TPL_PATH.exists():
        rpt.info('R1', f'新模板不存在, 跳过 (旧模式): {TPL_PATH}')
        return
    green = _template_green_months()
    if not green:
        rpt.info('R1', '模板无标绿月份')
        return

    if _is_new_mode():
        actual = _actual_source_by_l4(green, {'流水', '收入', '渠道成本', 'CP成本', 'IP成本', '买量成本', '营销费用'})
        actual_months = set(actual['ym'].dropna().unique()) if not actual.empty else set()
        step11_months = set()
        if STEP11_XLSX.exists():
            s11 = pd.read_excel(STEP11_XLSX, usecols=['月份', '入账科目', '金额'])
            s11['月份'] = s11['月份'].apply(_parse_month)
            s11 = s11.dropna(subset=['月份'])
            s11 = s11[(s11['入账科目'] == '流水') & (s11['金额'].abs() > 1)]
            step11_months = set(s11['月份'].dt.strftime('%Y-%m').unique())
        rpt.info('R1', f'模板标绿月份: {sorted(green)}; 实际源月份: {sorted(actual_months)}; 第十一步流水月份: {sorted(step11_months)}')
        ghost = green - (actual_months & step11_months)
        source = f'{ACTUAL_SOURCE_DB} / 月度预测-不递延-第十一步-当年数据.xlsx'
        suggestion = '确认展示报表实际源和第十一步是否已接入该月实际数'
    else:
        step1 = _step1_actual_months()
        rpt.info('R1', f'模板标绿月份: {sorted(green)}; step1 入账实际数月份: {sorted(step1)}')
        ghost = green - step1
        source = '月度预测流水_新格式.xlsx / step1 入账数值'
        suggestion = '确认该月实际数是否已回填，或取消该月标绿'

    if ghost:
        for ym in sorted(ghost):
            rpt.err('R1', f'模板标绿但实际源/第十一步未接上，后续该月会数据空洞',
                    month=ym, game='全体', account='标绿实际数',
                    source=source,
                    suggestion=suggestion)


def rule_R2_step11_continuity(rpt: Report):
    """第十一步关键科目按月连续"""
    if not STEP11_XLSX.exists():
        rpt.warn('R2', f'第十一步输出不存在: {STEP11_XLSX}')
        return
    df = pd.read_excel(STEP11_XLSX)
    df['月份'] = df['月份'].apply(_parse_month)
    df = df.dropna(subset=['月份'])
    df = _filter_report_months(df)
    df['ym'] = df['月份'].dt.strftime('%Y-%m')

    today = datetime.now()
    months = sorted(df['ym'].unique())
    if not months:
        rpt.err('R2', '第十一步无任何数据')
        return
    rpt.info('R2', f'第十一步月份覆盖 {months[0]} ~ {months[-1]} 共 {len(months)} 个月')

    critical = ['流水', 'CP成本', 'IP成本', '渠道成本', '收入']
    pivot = df.pivot_table(index='ym', columns='入账科目', values='金额', aggfunc='sum')
    for m in months:
        if pd.Timestamp(m + '-01') > pd.Timestamp(today):
            break  # 未来月份, 不必每个科目都全
        for c in critical:
            if c not in pivot.columns:
                rpt.warn('R2', f'第十一步整表未含该科目',
                         month=m, game='全体合计', account=c,
                         source='月度预测-不递延-第十一步-当年数据.xlsx',
                         suggestion='检查上游是否没有生成该科目')
                break
            if pd.isna(pivot.loc[m, c]) or pivot.loc[m, c] == 0:
                rpt.err('R2', f'第十一步该月该科目金额为空或为 0',
                        month=m, game='全体合计', account=c,
                        current=pivot.loc[m, c],
                        source='月度预测-不递延-第十一步-当年数据.xlsx',
                        suggestion='先看该月该科目在 step1/预测数据合并里是否存在')


def rule_R3_mom_jump(rpt: Report):
    """月环比突变 > MOM_TOL 自动找空洞 (主流水 / CP / 渠道 / 收入)"""
    if not STEP11_XLSX.exists(): return
    df = pd.read_excel(STEP11_XLSX)
    df['月份'] = df['月份'].apply(_parse_month)
    df = df.dropna(subset=['月份'])
    df = _filter_report_months(df)
    df['ym'] = df['月份'].dt.strftime('%Y-%m')

    target = ['流水', 'CP成本', '渠道成本', '收入']
    for c in target:
        sub_total = df[df['入账科目'] == c].groupby('ym', as_index=False)['金额'].sum().sort_values('ym').reset_index(drop=True)
        # 按 (四级, ym) 透视, 用于回溯每月每四级贡献
        by_l4 = df[df['入账科目'] == c].groupby(['ym', '四级游戏名称'], as_index=False)['金额'].sum()

        for i in range(1, len(sub_total)):
            prev, curr = sub_total.loc[i-1, '金额'], sub_total.loc[i, '金额']
            prev_ym, curr_ym = sub_total.loc[i-1, 'ym'], sub_total.loc[i, 'ym']
            if prev == 0 or pd.isna(prev) or pd.isna(curr):
                continue
            if abs(prev) < MOM_BASE_MIN:
                continue  # 上月基数小, 新游戏从 0 起步不算异常
            ratio = abs((curr - prev) / prev)
            if ratio > MOM_TOL:
                rpt.warn('R3', f'{curr_ym} {c} 环比突变 {ratio*100:.0f}% '
                               f'(上月 {prev:,.0f} → 当月 {curr:,.0f})',
                         month=curr_ym, game='全体合计', account=c,
                         current=curr, compare=prev, diff=curr - prev, pct=ratio,
                         source='月度预测-不递延-第十一步-当年数据.xlsx',
                         suggestion='看下方贡献游戏，确认是预测放量还是数据异常')
                # top 3 贡献四级
                prev_l4 = by_l4[by_l4['ym'] == prev_ym].set_index('四级游戏名称')['金额']
                curr_l4 = by_l4[by_l4['ym'] == curr_ym].set_index('四级游戏名称')['金额']
                delta = curr_l4.subtract(prev_l4, fill_value=0).sort_values(
                    key=lambda s: s.abs(), ascending=False).head(3)
                for l4, d in delta.items():
                    pv = prev_l4.get(l4, 0)
                    cv = curr_l4.get(l4, 0)
                    rpt.warn('R3', f'该游戏贡献了本月环比变化: {pv:,.0f} → {cv:,.0f}',
                             month=curr_ym, game=l4, account=c,
                             current=cv, compare=pv, diff=d,
                             source='月度预测-不递延-第十一步-当年数据.xlsx',
                             suggestion='如果这是上线/放量游戏，可以忽略；否则检查预测表该游戏该月')


def rule_R4_sign(rpt: Report):
    """符号校验: 流水/收入 应正; 费用类应负"""
    if not STEP11_XLSX.exists(): return
    df = pd.read_excel(STEP11_XLSX)
    df['月份'] = df['月份'].apply(_parse_month)
    df = df.dropna(subset=['月份'])
    df = _filter_report_months(df)
    df['ym'] = df['月份'].dt.strftime('%Y-%m')

    g = df.groupby(['ym', '入账科目'], as_index=False)['金额'].sum()
    for _, r in g.iterrows():
        amt, sci = r['金额'], r['入账科目']
        if pd.isna(amt) or amt == 0: continue
        if sci in POSITIVE_METRICS and amt < 0:
            rpt.err('R4', f'该科目金额符号反，应为正数',
                    month=r['ym'], game='全体合计', account=sci, current=amt,
                    source='月度预测-不递延-第十一步-当年数据.xlsx')
        elif sci in NEGATIVE_METRICS and amt > 0:
            rpt.err('R4', f'该科目金额符号反，应为负数',
                    month=r['ym'], game='全体合计', account=sci, current=amt,
                    source='月度预测-不递延-第十一步-当年数据.xlsx')


def rule_R5_unmatched(rpt: Report):
    """未匹配率
    第七步未匹配文件是旧模式专属概念 (按比例拆分时的未匹配), 新模式不生成.
    用 mtime 比对第七步主输出判断是否为本次运行产物; 旧文件直接 skip.
    """
    main_mtime = STEP7_XLSX.stat().st_mtime if STEP7_XLSX.exists() else 0
    checks = [(STEP7_UNMATCH, '第七步', 200), (STEP8_UNMATCH, '第八步', 3000),
              (STEP9_UNMATCH, '第九步', 3000)]
    for path, name, thr in checks:
        if not path.exists():
            rpt.info('R5', f'{name} 无未匹配文件 (新模式正常或全匹配)')
            continue
        # 旧文件 (mtime 早于主输出) 视为残留, skip
        if main_mtime and path.stat().st_mtime < main_mtime - 1:
            rpt.info('R5', f'{name} 未匹配文件是旧 run 残留 (mtime 早于主输出), skip')
            continue
        try:
            df_unmatch = pd.read_excel(path)
            if '月份' in df_unmatch.columns:
                df_unmatch['月份'] = df_unmatch['月份'].apply(_parse_month)
                df_unmatch = df_unmatch.dropna(subset=['月份'])
                df_unmatch = _filter_report_months(df_unmatch)
            n = len(df_unmatch)
        except Exception as e:
            rpt.warn('R5', f'{name} 未匹配文件读失败: {e}')
            continue
        if n > thr:
            rpt.warn('R5', f'{name} 未匹配行数 {n} 超阈值 {thr}',
                     month='全期间', game='见下方明细', account='未匹配',
                     current=n, compare=thr, diff=n - thr,
                     source=str(path),
                     suggestion='优先看下方行数最多的游戏/科目/月')
            detail_cols = [c for c in ['月份', '四级游戏名称', '二级游戏名称', '入账科目', '入账科目二级分类']
                           if c in df_unmatch.columns]
            if detail_cols:
                df_detail = df_unmatch.copy()
                if '月份' in df_detail.columns:
                    df_detail['月份'] = df_detail['月份'].apply(
                        lambda v: _parse_month(v).strftime('%Y-%m') if _parse_month(v) else ''
                    )
                if '四级游戏名称' not in df_detail.columns and '二级游戏名称' in df_detail.columns:
                    df_detail['四级游戏名称'] = df_detail['二级游戏名称']
                group_cols = [c for c in ['月份', '四级游戏名称', '入账科目', '入账科目二级分类']
                              if c in df_detail.columns]
                top = df_detail.groupby(group_cols, dropna=False).size().reset_index(name='未匹配行数')
                top = top.sort_values('未匹配行数', ascending=False).head(20)
                for _, row in top.iterrows():
                    rpt.warn('R5', f'{name} 未匹配明细，共 {int(row["未匹配行数"])} 行',
                             month=row.get('月份', ''),
                             game=row.get('四级游戏名称', ''),
                             account=row.get('入账科目', ''),
                             sub_account=row.get('入账科目二级分类', ''),
                             current=int(row['未匹配行数']),
                             source=str(path),
                             suggestion='检查预测表是否有该游戏/科目的对应月份，或比例模板是否覆盖')
        else:
            rpt.info('R5', f'{name} 未匹配 {n} 行 (阈值 {thr})')


def rule_R7_template_actual_match_step1(rpt: Report):
    """模板标绿月份的流水/买量/营销 vs step1 入账数值同月合计 (容差 1%)"""
    if not TPL_PATH.exists() or not STEP1_PARQUET.exists():
        rpt.info('R7', '模板或 step1 缺失, 跳过')
        return
    green = _template_green_months()
    if not green:
        rpt.info('R7', '模板无标绿月份, 跳过')
        return
    # 读模板长格式 (只取标绿月份); 排除「还原」四级行避免双计
    df = pd.read_excel(TPL_PATH).dropna(subset=['二级游戏名称','四级游戏名称','入账科目'])
    df = df[~df['四级游戏名称'].astype(str).str.contains('还原', na=False)].copy()
    non_month = {'一级游戏名称','二级游戏名称','三级游戏名称','四级游戏名称','币种','入账科目'}
    mon_cols = [c for c in df.columns if c not in non_month]
    green_cols = [c for c in mon_cols if _parse_month(c) and _parse_month(c).strftime('%Y-%m') in green]

    metric_map = {'流水': '流水', '买量成本': '买量成本', '营销费用': '营销费用'}
    if _is_new_mode():
        actual = _actual_source_by_l4(green, set(metric_map.values()))
        if actual.empty:
            rpt.warn('R7', '实际源无任何标绿月份数据',
                     month='全期间', game='全体', account='实际源',
                     source=str(ACTUAL_SOURCE_DB),
                     suggestion='确认展示报表第六步实际数是否已更新')
            return
    else:
        s1 = pd.read_parquet(STEP1_PARQUET)
        s1['ym'] = s1['入账月份'].apply(lambda v: _parse_month(v).strftime('%Y-%m') if _parse_month(v) else None)
        s1 = s1[s1['ym'].isin(green)]
        if s1.empty:
            rpt.warn('R7', f'step1 入账数值无任何标绿月份数据')
            return

    for col in green_cols:
        ym = _parse_month(col).strftime('%Y-%m')
        for tpl_metric, step1_metric in metric_map.items():
            tpl_v = df.loc[df['入账科目'] == tpl_metric, col].sum(skipna=True)
            if _is_new_mode():
                source_name = '实际源'
                cmp_v = actual.loc[(actual['ym'] == ym) & (actual['入账科目'] == step1_metric), '金额'].sum()
                detail_by_l4 = actual.loc[(actual['ym'] == ym) & (actual['入账科目'] == step1_metric)] \
                                      .groupby('四级游戏名称')['金额'].sum()
                source_path = str(ACTUAL_SOURCE_DB)
            else:
                source_name = 'step1'
                cmp_v = s1.loc[(s1['ym'] == ym) & (s1['入账科目'] == step1_metric), '金额'].sum()
                detail_by_l4 = s1.loc[(s1['ym'] == ym) & (s1['入账科目'] == step1_metric)] \
                                  .groupby('四级游戏名称')['金额'].sum()
                source_path = '月度预测流水_新格式.xlsx / step1 入账数值'
            if abs(cmp_v) < 1.0 and abs(tpl_v) < 1.0:
                continue
            diff = tpl_v - cmp_v
            rel = abs(diff) / max(abs(cmp_v), 1.0)
            if rel > 0.01:
                rpt.warn('R7', f'{ym} {tpl_metric} 模板 {tpl_v:,.0f} vs {source_name} {cmp_v:,.0f} '
                                f'差 {diff:+,.0f} ({rel*100:.1f}%)',
                         month=ym, game='全体合计', account=tpl_metric,
                         current=tpl_v, compare=cmp_v, diff=diff, pct=rel,
                         source=source_path,
                         suggestion='看下方贡献游戏，优先检查差异最大的四级游戏')
                # 输出 top 3 贡献四级辅助排查
                tpl_by_l4 = df.loc[df['入账科目'] == tpl_metric].groupby('四级游戏名称')[col].sum()
                cmp = pd.concat([tpl_by_l4.rename('tpl'), detail_by_l4.rename('actual')], axis=1).fillna(0)
                cmp['差'] = cmp['tpl'] - cmp['actual']
                top = cmp.reindex(cmp['差'].abs().sort_values(ascending=False).index).head(3)
                for l4, row in top.iterrows():
                    rpt.warn('R7', f'模板实际数差异明细: 模板 {row["tpl"]:,.0f}, {source_name} {row["actual"]:,.0f}',
                             month=ym, game=l4, account=tpl_metric,
                             current=row['tpl'], compare=row['actual'], diff=row['差'],
                             source=source_path,
                             suggestion='检查新格式预测表该游戏该月实际数回填')


def rule_R8_step11_actual_match_step1(rpt: Report):
    """第十一步标绿月份实际数传递校验"""
    if not STEP11_XLSX.exists() or not STEP1_PARQUET.exists():
        return
    green = _template_green_months()
    if not green:
        return
    s11 = pd.read_excel(STEP11_XLSX)
    s11['月份'] = s11['月份'].apply(_parse_month)
    s11 = s11.dropna(subset=['月份'])
    s11 = _filter_report_months(s11)
    s11 = s11[~s11['四级游戏名称'].astype(str).str.contains('还原', na=False)].copy()
    s11['ym'] = s11['月份'].dt.strftime('%Y-%m')

    if _is_new_mode():
        metric_pairs = [('流水', ['流水']), ('市场投入', ['买量成本', '营销费用'])]
        actual = _actual_source_by_l4(green, {'流水', '买量成本', '营销费用'})
        source_name = '实际源'
        source_path = str(ACTUAL_SOURCE_DB)
    else:
        metric_pairs = [('流水', ['流水']), ('收入', ['收入'])]
        s1 = pd.read_parquet(STEP1_PARQUET)
        s1['ym'] = s1['入账月份'].apply(lambda v: _parse_month(v).strftime('%Y-%m') if _parse_month(v) else None)
        source_name = 'step1'
        source_path = '月度预测-不递延-第十一步-当年数据.xlsx / step1 入账数值'

    for ym in sorted(green):
        for metric, source_metrics in metric_pairs:
            v11 = s11.loc[(s11['ym'] == ym) & (s11['入账科目'] == metric), '金额'].sum()
            if _is_new_mode():
                v1 = actual.loc[(actual['ym'] == ym) & (actual['入账科目'].isin(source_metrics)), '金额'].sum()
                source_by_l4 = actual.loc[(actual['ym'] == ym) & (actual['入账科目'].isin(source_metrics))] \
                                  .groupby('四级游戏名称')['金额'].sum()
            else:
                v1 = s1.loc[(s1['ym'] == ym) & (s1['入账科目'].isin(source_metrics)), '金额'].sum()
                source_by_l4 = s1.loc[(s1['ym'] == ym) & (s1['入账科目'].isin(source_metrics))] \
                                .groupby('四级游戏名称')['金额'].sum()
            if abs(v1) < 1.0 and abs(v11) < 1.0:
                continue
            rel = abs(v11 - v1) / max(abs(v1), 1.0)
            if rel > 0.01:
                rpt.warn('R8', f'{ym} {metric} 第十一步 {v11:,.0f} vs {source_name} {v1:,.0f} '
                                f'差 {v11-v1:+,.0f} ({rel*100:.1f}%)',
                         month=ym, game='全体合计', account=metric,
                         current=v11, compare=v1, diff=v11 - v1, pct=rel,
                         source=source_path,
                         suggestion='看下方贡献游戏，确认最终产物是否重复、漏带或仍带预测值')
                s11_by_l4 = s11.loc[(s11['ym'] == ym) & (s11['入账科目'] == metric)] \
                              .groupby('四级游戏名称')['金额'].sum()
                cmp = pd.concat([s11_by_l4.rename('step11'), source_by_l4.rename('actual')], axis=1).fillna(0)
                cmp['差'] = cmp['step11'] - cmp['actual']
                top = cmp.reindex(cmp['差'].abs().sort_values(ascending=False).index).head(5)
                for l4, row in top.iterrows():
                    rpt.warn('R8', f'第十一步与{source_name}差异明细: 第十一步 {row["step11"]:,.0f}, {source_name} {row["actual"]:,.0f}',
                             month=ym, game=l4, account=metric,
                             current=row['step11'], compare=row['actual'], diff=row['差'],
                             source=source_path,
                             suggestion='检查该游戏在第十一步是否被预测/实际重复带入')


def rule_R6_deferred_rate(rpt: Report):
    """递延游戏看递延率; 不递延游戏看递延前后是否一致"""
    if not DEFERRED_RATE.exists():
        rpt.warn('R6', f'递延率文件不存在: {DEFERRED_RATE}')
        return
    try:
        df = pd.read_excel(DEFERRED_RATE)
    except Exception as e:
        rpt.warn('R6', f'递延率读取失败: {e}')
        return
    rate_cols = [c for c in df.columns if '递延率' in str(c)]
    if not rate_cols:
        rpt.warn('R6', '递延率文件未含 *递延率 列')
        return

    if '月份' in df.columns:
        df['月份'] = df['月份'].apply(_parse_month)
        df = df.dropna(subset=['月份'])
        df = _filter_report_months(df)

    defer_flag = _load_defer_flag()
    df = df.merge(defer_flag, on='四级游戏名称', how='left')

    unknown = df[df['是否递延'].isna()]
    if not unknown.empty:
        top_unknown = unknown[['月份', '四级游戏名称']].drop_duplicates().head(20)
        rpt.warn('R6', f'递延使用映射缺失 {unknown["四级游戏名称"].nunique()} 个游戏',
                 month='全期间', game='见下方明细', account='是否递延',
                 current=unknown['四级游戏名称'].nunique(),
                 source=str(MAPPING_XLSX),
                 suggestion='在 handle-mapping表.xlsx 的「递延使用」补充这些四级游戏')
        for _, row in top_unknown.iterrows():
            month = _parse_month(row.get('月份'))
            rpt.warn('R6', f'该游戏缺少是否递延映射',
                     month=month.strftime('%Y-%m') if month is not None else '',
                     game=row.get('四级游戏名称', ''),
                     account='是否递延',
                     source=str(MAPPING_XLSX),
                     suggestion='补充「是否递延」后再判断递延率')

    if DEFERRED_STEP6.exists():
        non_defer_detail = pd.read_parquet(DEFERRED_STEP6)
        non_defer_detail['月份'] = pd.to_datetime(non_defer_detail['月份'])
        non_defer_detail = _filter_report_months(non_defer_detail)
        non_defer_detail = non_defer_detail.merge(defer_flag, on='四级游戏名称', how='left')
        if '是否递延_y' in non_defer_detail.columns:
            defer_series = non_defer_detail['是否递延_y'].fillna(non_defer_detail.get('是否递延_x'))
        else:
            defer_series = non_defer_detail['是否递延']
        non_defer_detail = non_defer_detail[defer_series.eq('否')].copy()
        if not non_defer_detail.empty:
            non_defer_detail['差异'] = (
                pd.to_numeric(non_defer_detail['递延后金额'], errors='coerce')
                - pd.to_numeric(non_defer_detail['金额'], errors='coerce')
            )
            group_cols = ['月份', '四级游戏名称', '入账科目', '入账科目二级分类']
            bad = non_defer_detail.groupby(group_cols, dropna=False, as_index=False)[['金额', '递延后金额', '差异']].sum()
            bad = bad[bad['差异'].abs() > NON_DEFER_DIFF_TOL].copy()
            if not bad.empty:
                rpt.info('R6', f'不递延游戏递延前后不一致 {len(bad)} 行',
                         month='全期间', game='见下方明细', account='递延前后一致性',
                         sub_account='是否递延=否',
                         current=len(bad),
                         source=str(DEFERRED_STEP6),
                         suggestion='不递延游戏不看递延率，应该修到递延前=递延后')
                bad = bad.sort_values('差异', key=lambda s: s.abs(), ascending=False).head(50)
                for _, row in bad.iterrows():
                    month = _parse_month(row.get('月份'))
                    rpt.err('R6', f'不递延游戏递延前后不一致: 递延前 {row["金额"]:,.0f}, 递延后 {row["递延后金额"]:,.0f}',
                            month=month.strftime('%Y-%m') if month is not None else '',
                            game=row.get('四级游戏名称', ''),
                            account=row.get('入账科目', ''),
                            sub_account=row.get('入账科目二级分类', ''),
                            current=row.get('递延后金额'),
                            compare=row.get('金额'),
                            diff=row.get('差异'),
                            source=str(DEFERRED_STEP6),
                            suggestion='该游戏是否递延=否，最终递延后金额应等于原始金额')

    df_rate = df[df['是否递延'].eq('是')].copy()
    if df_rate.empty:
        rpt.info('R6', '没有需要跑递延的游戏，跳过递延率区间检查')
        return

    for c in rate_cols:
        s = pd.to_numeric(df_rate[c], errors='coerce')
        n_zero = ((s == 0)).sum()
        n_inf = (~s.between(-1e9, 1e9, inclusive='both')).sum() if s.notna().any() else 0
        n_nan = s.isna().sum()
        n_out = ((s > 0) & ((s < RATE_LOWER) | (s > RATE_UPPER))).sum()
        if n_zero or n_inf or n_nan:
            rpt.warn('R6', f'{c}: 零值 {n_zero}, inf/nan {n_inf+n_nan} 行',
                     month='全期间', game='见下方明细', account=c,
                     sub_account='是否递延=是',
                     current=n_zero + n_inf + n_nan,
                     source=str(DEFERRED_RATE),
                     suggestion='这里只检查需要跑递延的游戏；递延率为 0/空通常表示该游戏该月缺递延前或递延后')
            bad = df_rate[s.isna() | (s == 0) | (~s.between(-1e9, 1e9, inclusive='both'))].head(30)
            for _, row in bad.iterrows():
                month = _parse_month(row.get('月份'))
                rpt.warn('R6', f'{c} 为 0/空/异常',
                         month=month.strftime('%Y-%m') if month is not None else '',
                         game=row.get('四级游戏名称', ''),
                         account=c,
                         sub_account='是否递延=是',
                         current=row.get(c),
                         source=str(DEFERRED_RATE),
                         suggestion='检查该游戏该月流水递延前/递延后是否为 0 或缺失')
        if n_out:
            rpt.warn('R6', f'{c}: 超出合理区间 [{RATE_LOWER},{RATE_UPPER}] 的 {n_out} 行',
                     month='全期间', game='见下方明细', account=c,
                     sub_account='是否递延=是',
                     current=n_out,
                     source=str(DEFERRED_RATE),
                     suggestion='这里只检查需要跑递延的游戏；递延率过高/过低时核对当月递延前和递延后')
            bad = df_rate[(s > 0) & ((s < RATE_LOWER) | (s > RATE_UPPER))].head(30)
            for _, row in bad.iterrows():
                month = _parse_month(row.get('月份'))
                rpt.warn('R6', f'{c} 超出合理区间 [{RATE_LOWER},{RATE_UPPER}]',
                         month=month.strftime('%Y-%m') if month is not None else '',
                         game=row.get('四级游戏名称', ''),
                         account=c,
                         sub_account='是否递延=是',
                         current=row.get(c),
                         source=str(DEFERRED_RATE),
                         suggestion='确认是否是新游戏/低基数导致；否则检查递延计算')


# ============================================================
# 入口
# ============================================================
def main():
    rpt = Report()
    print("=" * 60)
    print(f"LX 月度预测校验 · {datetime.now():%Y-%m-%d %H:%M:%S}")
    print("=" * 60)

    for fn in [rule_R1_green_vs_step1, rule_R2_step11_continuity,
               rule_R3_mom_jump, rule_R4_sign,
               rule_R5_unmatched, rule_R6_deferred_rate,
               rule_R7_template_actual_match_step1,
               rule_R8_step11_actual_match_step1]:
        try:
            fn(rpt)
        except Exception as e:
            rpt.warn(fn.__name__, f'规则执行异常: {e}')

    # 写报告 (桌面顶层, 方便一眼看到)
    period = datetime.now().strftime('%Y%m%d')
    excel_path = OUT_DIR / f'LX月度预测校验报告_{period}.xlsx'
    detail_df = rpt.to_dataframe()
    summary_rows = [
        {'项目': '生成时间', '内容': datetime.now().strftime('%Y-%m-%d %H:%M:%S')},
        {'项目': '需要处理', '内容': len(rpt.errors)},
        {'项目': '需要关注', '内容': len(rpt.warns)},
        {'项目': '信息', '内容': len(rpt.infos)},
        {'项目': '看哪里', '内容': '先看本 sheet 下方的重点问题，再到「校验明细」按游戏/科目筛选'},
    ]
    summary_df = pd.DataFrame(summary_rows)
    top_df = detail_df[detail_df['严重程度'].isin(['需要处理', '需要关注'])].copy()
    top_df = top_df[['严重程度', '检查项', '月份', '游戏', '科目', '二级科目',
                     '差异', '问题说明', '建议']].head(50)

    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        summary_df.to_excel(writer, index=False, sheet_name='摘要', startrow=1)
        top_df.to_excel(writer, index=False, sheet_name='摘要', startrow=9)
        detail_df.to_excel(writer, index=False, sheet_name='校验明细')

    wb = load_workbook(excel_path)
    header_fill = PatternFill('solid', fgColor='1F4E78')
    header_font = Font(bold=True, color='FFFFFF')

    ws = wb['摘要']
    ws.cell(row=1, column=1, value='LX 月度预测校验报告').font = Font(bold=True, size=14)
    ws.cell(row=8, column=1, value='重点问题').font = Font(bold=True, size=12)
    for row_num in (2, 10):
        for cell in ws[row_num]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
    for col, width in {
        'A': 12, 'B': 22, 'C': 12, 'D': 18, 'E': 16,
        'F': 18, 'G': 16, 'H': 58, 'I': 42,
    }.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=11):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=cell.column in (8, 9))
            cell.border = BORDER
        row[6].number_format = '#,##0.00'

    ws = wb['校验明细']
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center')
    widths = {
        'A': 12, 'B': 22, 'C': 12, 'D': 18, 'E': 16, 'F': 18,
        'G': 16, 'H': 16, 'I': 16, 'J': 12, 'K': 52, 'L': 34, 'M': 42,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=cell.column in (11, 12, 13))
            cell.border = BORDER
        for idx in (7, 8, 9):
            row[idx - 1].number_format = '#,##0.00'
        row[9].number_format = '0.00%'
    wb.save(excel_path)

    # stdout 简洁汇总
    print(f"ERROR={len(rpt.errors)}  WARN={len(rpt.warns)}  INFO={len(rpt.infos)}")
    if rpt.errors:
        print("\n❌ 需要处理:")
        for row in [r for r in rpt.rows if r['严重程度'] == '需要处理'][:10]:
            print(f"  {row['月份']} {row['游戏']} {row['科目']} | {row['问题说明']}")
        if len(rpt.errors) > 10:
            print(f"  ... 还有 {len(rpt.errors)-10} 条, 见报告")
    if rpt.warns:
        print(f"\n⚠️  需要关注 (前 5 条):")
        for row in [r for r in rpt.rows if r['严重程度'] == '需要关注'][:5]:
            print(f"  {row['月份']} {row['游戏']} {row['科目']} | {row['问题说明']}")
    print(f"\nExcel报告: {excel_path}")
    # 不 exit 1, 让操作流程末尾挂上后不会阻塞


if __name__ == '__main__':
    main()
