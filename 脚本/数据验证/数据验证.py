#!/usr/bin/env python3
"""
数据验证.py — LX系统化展示报表数据异常检测
===========================================
在展示报表数据源生成完成后运行，检测原始数据中的异常情况。

检测项：
  1. 成本科目月度聚合为正数（应为负数）
  2. 成本科目【日级】连续 N 天为正数（≥CONSEC_POS_DAYS，月合计为负也能抓到尾段反号）
  3. 买量单价（买量成本/买量新增账号）月环比涨幅 ≥40%
  4. 日DAU日环比波动 ≥40%
  5. 流水/收入 日环比 ≥10 倍（覆盖 ETL 写入语义切换造成的日级跳变）

输出：
  控制台告警 + 写入 /Users/yuqingchen/Desktop/LX系统化/输出/数据验证报告_{period}.txt
"""
from __future__ import annotations

import sys
from datetime import date, datetime
from pathlib import Path

import duckdb

# ── 路径配置 ──────────────────────────────────────────────────────────
DB_PATH = Path(
    "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源"
    "/展示报表数据源-第六步-添加临时数据源.duckdb"
)
OUTPUT_DIR = Path("/Users/yuqingchen/Desktop/LX系统化/输出")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ── 游戏列表：(二级游戏名称, 是否国服)
# 国服用 买量新增账号 计算买量单价；海外用 新增账号
GAMES = [
    ('Star国服', True),
    ('StarG',    False),
    ('M2国服',   True),
    ('M2G',      False),
    ('UWM国服',  True),
    ('SG1国服',  True),
    ('ROR国服',  True),
]

# ── 成本科目（月度聚合应为负数；HC为人头数，不纳入）────────────────────
COST_ITEMS = [
    'CP成本', 'IP成本', '买量成本', '其他费用', '发行人力',
    '变动成本', '客服&信息处理', '手续费',
    '渠道成本', '研发成本', '税金', '营销费用', '运维成本',
]
MARKET_COST_ITEMS = ('买量成本', '营销费用')

BUY_COST_MOM_THRESHOLD = 0.40   # 买量单价月环比告警阈值
DAU_DOD_THRESHOLD      = 0.40   # DAU日环比告警阈值
CONSEC_POS_DAYS        = 2      # 成本科目日级连续正数告警阈值（天）
REV_DOD_X_THRESHOLD    = 10.0   # 流水/收入 日环比倍数阈值（大于此倍数或小于其倒数都告警）
REV_DOD_MIN_BASE       = 1_000_000  # 流水/收入 上一日基数 < 此值时跳过（避新游开服假阳）


def _anchor_period(arg: str | None = None) -> str:
    """锚定月份：默认=当月，格式 YYMM"""
    if arg:
        return arg
    today = date.today()
    return f"{today.year % 100:02d}{today.month:02d}"


def _prev_period(period: str) -> str:
    """2605 → 2604；2601 → 2512"""
    y = 2000 + int(period[:2])
    m = int(period[2:])
    if m == 1:
        return f"{(y - 1) % 100:02d}12"
    return f"{y % 100:02d}{m - 1:02d}"


def _periods_to_validate(arg: str | None = None) -> list[str]:
    """返回需要验证的月份列表：[上月, 当月]"""
    anchor = _anchor_period(arg)
    return [_prev_period(anchor), anchor]


def _month_str(period: str) -> str:
    """2604 → '2026-04-01'"""
    y = 2000 + int(period[:2])
    m = int(period[2:])
    return f"{y}-{m:02d}-01"


def _prev_month(month_str: str) -> str:
    y, m = int(month_str[:4]), int(month_str[5:7])
    if m == 1:
        return f"{y-1}-12-01"
    return f"{y}-{m-1:02d}-01"


# ── 检测函数 ──────────────────────────────────────────────────────────

def check_cost_signs(con, game: str, month_str: str) -> list[str]:
    items_sql = ", ".join(f"'{x}'" for x in COST_ITEMS)
    market_items_sql = ", ".join(f"'{x}'" for x in MARKET_COST_ITEMS)
    rows = con.execute(f"""
        WITH monthly_cost AS (
            SELECT
                CASE
                    WHEN 考核科目 IN ({market_items_sql}) THEN '市场投入'
                    ELSE 考核科目
                END AS cost_item,
                SUM(数值) as total
            FROM data
            WHERE 月份=? AND 数据类型='实际数'
              AND 二级游戏名称=?
              AND 考核科目 IN ({items_sql})
            GROUP BY 1
        )
        SELECT cost_item, total
        FROM monthly_cost
        WHERE total > 0.01
        ORDER BY total DESC
    """, [month_str, game]).fetchall()
    return [
        f"[成本符号] {game} {item} 月度合计为正数 {total:+.1f}（应为负数）"
        for item, total in rows
    ]


def check_buy_unit_cost_mom(con, game: str, month_str: str) -> list[str]:
    prev = _prev_month(month_str)

    def _get(m):
        cost = abs((con.execute(
            "SELECT SUM(数值) FROM data WHERE 月份=? AND 数据类型='实际数' AND 二级游戏名称=? AND 考核科目='买量成本'",
            [m, game]).fetchone()[0] or 0))
        new_u = (con.execute(
            "SELECT SUM(数值) FROM data WHERE 月份=? AND 数据类型='实际数' AND 二级游戏名称=? AND 考核科目='买量新增账号'",
            [m, game]).fetchone()[0] or 0)
        return cost, new_u

    cost_cur, new_cur = _get(month_str)
    cost_pre, new_pre = _get(prev)

    if not all([cost_cur > 0, cost_pre > 0, new_cur > 0, new_pre > 0]):
        return []

    unit_cur = cost_cur / new_cur
    unit_pre = cost_pre / new_pre
    mom = (unit_cur - unit_pre) / unit_pre

    if abs(mom) < BUY_COST_MOM_THRESHOLD:
        return []

    direction = "上涨" if mom > 0 else "下降"
    return [
        f"[买量单价] {game} 月环比{direction} {abs(mom)*100:.0f}%："
        f"本月 {unit_cur:.1f} vs 上月 {unit_pre:.1f}（元/人）"
    ]


def check_dau_dod(con, game: str, month_str: str) -> list[dict]:
    """DAU日环比波动检测，返回结构化告警列表。"""
    rows = con.execute("""
        SELECT 日期::DATE as d, SUM(数值)/10000 as dau
        FROM data
        WHERE 月份=? AND 数据类型='实际数' AND 数据来源='日数据'
          AND 考核科目='活跃账号' AND 二级游戏名称=?
        GROUP BY d
        HAVING SUM(数值) > 0
        ORDER BY d
    """, [month_str, game]).fetchall()

    alerts = []
    for i in range(1, len(rows)):
        d_prev, dau_prev = rows[i - 1]
        d_cur,  dau_cur  = rows[i]
        if dau_prev <= 0:
            continue
        dod = (dau_cur - dau_prev) / dau_prev
        if abs(dod) >= DAU_DOD_THRESHOLD:
            direction = "跳升" if dod > 0 else "骤降"
            alerts.append({
                "type": "DAU日环比波动",
                "game": game,
                "date": str(d_cur),
                "direction": direction,
                "dod_pct": round(dod * 100, 1),
                "dau_cur": round(dau_cur, 2),
                "dau_prev": round(dau_prev, 2),
                "message": (
                    f"[DAU波动] {game} {d_cur} 日环比{direction} {abs(dod)*100:.0f}%："
                    f"{dau_cur:.2f}万 vs 前日 {dau_prev:.2f}万"
                ),
            })
    return alerts


def check_revenue_dod(con, game: str, month_str: str) -> list[dict]:
    """流水/收入 日环比突变检测（≥ REV_DOD_X_THRESHOLD 倍 且上一日 ≥ REV_DOD_MIN_BASE）.
    覆盖如「数据源 ETL 写入语义切换」造成的日级流水跳变 (例: M2国服 6/2 = 1.34亿 vs 6/1 = 18万).
    """
    rows = con.execute("""
        SELECT 考核科目, 日期::DATE AS d, SUM(数值) AS amt
        FROM data
        WHERE 月份=? AND 数据类型='实际数' AND 数据来源='日数据'
          AND 考核科目 IN ('流水','收入')
          AND 二级游戏名称=?
        GROUP BY 考核科目, d
        HAVING SUM(数值) > 0
        ORDER BY 考核科目, d
    """, [month_str, game]).fetchall()

    alerts = []
    prev = {}  # {item: (date, amount)}
    for item, d, amt in rows:
        if item in prev:
            pd_, pamt = prev[item]
            if pamt >= REV_DOD_MIN_BASE and pamt > 0:
                x = amt / pamt
                if x >= REV_DOD_X_THRESHOLD or x <= 1.0 / REV_DOD_X_THRESHOLD:
                    direction = "跳升" if x > 1 else "骤降"
                    alerts.append({
                        "type": "流水日环比突变",
                        "game": game,
                        "date": str(d),
                        "item": item,
                        "direction": direction,
                        "ratio_x": round(x, 1),
                        "amt_cur": round(amt, 2),
                        "amt_prev": round(pamt, 2),
                        "message": (
                            f"[{item}日突变] {game} {d} {direction} {x:.0f}倍："
                            f"{amt:,.0f} vs 前日 {pamt:,.0f}"
                        ),
                    })
        prev[item] = (d, amt)
    return alerts


# ── 成本/买量告警也结构化 ─────────────────────────────────────────────

def check_cost_signs_structured(con, game: str, month_str: str) -> list[dict]:
    items_sql = ", ".join(f"'{x}'" for x in COST_ITEMS)
    market_items_sql = ", ".join(f"'{x}'" for x in MARKET_COST_ITEMS)
    rows = con.execute(f"""
        WITH monthly_cost AS (
            SELECT
                CASE
                    WHEN 考核科目 IN ({market_items_sql}) THEN '市场投入'
                    ELSE 考核科目
                END AS cost_item,
                SUM(数值) as total
            FROM data
            WHERE 月份=? AND 数据类型='实际数'
              AND 二级游戏名称=?
              AND 考核科目 IN ({items_sql})
            GROUP BY 1
        )
        SELECT cost_item, total
        FROM monthly_cost
        WHERE total > 0.01
        ORDER BY total DESC
    """, [month_str, game]).fetchall()
    return [{"type": "成本符号异常", "game": game, "date": "",
             "item": item, "value": round(total, 2),
             "message": f"[成本符号] {game} {item} 月度合计 {total:+.1f}（应为负数）"}
            for item, total in rows]


def check_cost_signs_daily_structured(con, game: str, month_str: str) -> list[dict]:
    """日级连续正数告警：成本科目（日数据/实际数）按日聚合，发现连续 ≥CONSEC_POS_DAYS 天为正即报警。
    这样即使月合计为负，尾段反号也会被抓到。"""
    items_sql = ", ".join(f"'{x}'" for x in COST_ITEMS)
    market_items_sql = ", ".join(f"'{x}'" for x in MARKET_COST_ITEMS)
    rows = con.execute(f"""
        SELECT
            CASE
                WHEN 考核科目 IN ({market_items_sql}) THEN '市场投入'
                ELSE 考核科目
            END AS cost_item,
            日期::DATE AS d,
            SUM(数值) AS s
        FROM data
        WHERE 月份=? AND 二级游戏名称=?
          AND 数据来源='日数据' AND 数据类型='实际数'
          AND 考核科目 IN ({items_sql})
          AND 日期 IS NOT NULL
        GROUP BY cost_item, 日期
        ORDER BY cost_item, 日期
    """, [month_str, game]).fetchall()

    from collections import defaultdict
    by_item: dict[str, list[tuple]] = defaultdict(list)
    for item, d, s in rows:
        by_item[item].append((d, float(s or 0)))

    alerts: list[dict] = []
    for item, day_list in by_item.items():
        run: list[tuple] = []
        runs: list[list[tuple]] = []
        for d, s in day_list:
            if s > 0.01:
                run.append((d, s))
            else:
                if len(run) >= CONSEC_POS_DAYS:
                    runs.append(run)
                run = []
        if len(run) >= CONSEC_POS_DAYS:
            runs.append(run)

        for r in runs:
            d_from, d_to = r[0][0], r[-1][0]
            total_pos = sum(s for _, s in r)
            alerts.append({
                "type": "成本日级正数",
                "game": game,
                "date": f"{d_from} ~ {d_to}",
                "item": item,
                "value": round(total_pos, 2),
                "message": (
                    f"[成本符号·日] {game} {item} 连续 {len(r)} 天日级为正 "
                    f"({d_from} ~ {d_to}, 合计 {total_pos:+.1f})（应为负数）"
                ),
            })
    return alerts


def check_buy_unit_cost_structured(con, game: str, month_str: str, is_cn: bool = True) -> list[dict]:
    prev = _prev_month(month_str)
    new_metric = '买量新增账号' if is_cn else '新增账号'

    def _get(m):
        cost = abs((con.execute(
            "SELECT SUM(数值) FROM data WHERE 月份=? AND 数据类型='实际数' AND 二级游戏名称=? AND 考核科目='买量成本'",
            [m, game]).fetchone()[0] or 0))
        new_u = (con.execute(
            f"SELECT SUM(数值) FROM data WHERE 月份=? AND 数据类型='实际数' AND 二级游戏名称=? AND 考核科目='{new_metric}'",
            [m, game]).fetchone()[0] or 0)
        return cost, new_u

    cost_cur, new_cur = _get(month_str)
    cost_pre, new_pre = _get(prev)
    if not all([cost_cur > 0, cost_pre > 0, new_cur > 0, new_pre > 0]):
        return []

    unit_cur = cost_cur / new_cur
    unit_pre = cost_pre / new_pre
    mom = (unit_cur - unit_pre) / unit_pre
    if abs(mom) < BUY_COST_MOM_THRESHOLD:
        return []

    direction = "上涨" if mom > 0 else "下降"
    return [{"type": "买量单价月环比", "game": game, "date": "",
             "mom_pct": round(mom * 100, 1),
             "unit_cur": round(unit_cur, 1), "unit_pre": round(unit_pre, 1),
             "message": (f"[买量单价] {game} 月环比{direction} {abs(mom)*100:.0f}%："
                         f"本月 {unit_cur:.1f} vs 上月 {unit_pre:.1f}（元/人）")}]


# ── Excel 输出 ────────────────────────────────────────────────────────

def write_excel(alerts: list[dict], period: str) -> Path:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment

    out_path = Path.home() / "Desktop" / f"数据验证报告_{period}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据验证告警"

    # 标题行
    headers = ["月份", "告警类型", "游戏", "日期", "告警说明"]
    header_fill = PatternFill("solid", fgColor="FF4444")
    ok_fill     = PatternFill("solid", fgColor="92D050")
    warn_fill   = PatternFill("solid", fgColor="FFCC00")

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill if alerts else ok_fill
        cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 60

    if not alerts:
        ws.cell(row=2, column=1, value="✅ 无异常，所有检测通过")
        ws.merge_cells("A2:E2")
        ws.cell(row=2, column=1).fill = ok_fill
    else:
        for row_idx, a in enumerate(alerts, 2):
            ws.cell(row=row_idx, column=1, value=a.get("month", ""))
            ws.cell(row=row_idx, column=2, value=a.get("type", ""))
            ws.cell(row=row_idx, column=3, value=a.get("game", ""))
            ws.cell(row=row_idx, column=4, value=a.get("date", ""))
            ws.cell(row=row_idx, column=5, value=a.get("message", ""))
            for col in range(1, 6):
                ws.cell(row=row_idx, column=col).fill = warn_fill

    # 摘要行
    summary_row = len(alerts) + 3
    ws.cell(row=summary_row, column=1,
            value=f"生成时间：{datetime.now():%Y-%m-%d %H:%M:%S}  共 {len(alerts)} 条告警")

    wb.save(str(out_path))
    return out_path


# ── 主逻辑 ────────────────────────────────────────────────────────────

_last_alert_count = 0
_fatal_error = False  # 仅致命错误（如DB缺失）才阻断操作流程


def run(arg: str | None = None) -> None:
    global _last_alert_count, _fatal_error

    if not DB_PATH.exists():
        print(f"[错误] 数据库不存在: {DB_PATH}")
        _fatal_error = True
        return

    periods = _periods_to_validate(arg)
    anchor = periods[-1]

    con = duckdb.connect(str(DB_PATH), read_only=True)
    all_alerts: list[dict] = []
    per_month_alerts: dict[str, list[dict]] = {}

    for period in periods:
        month_str = _month_str(period)
        month_alerts: list[dict] = []
        for game, is_cn in GAMES:
            month_alerts += check_cost_signs_structured(con, game, month_str)
            month_alerts += check_cost_signs_daily_structured(con, game, month_str)
            month_alerts += check_buy_unit_cost_structured(con, game, month_str, is_cn=is_cn)
            month_alerts += check_dau_dod(con, game, month_str)
            month_alerts += check_revenue_dod(con, game, month_str)
        for a in month_alerts:
            a["month"] = period
        per_month_alerts[period] = month_alerts
        all_alerts += month_alerts

    con.close()

    # 控制台输出（按月份分组）
    sep = "=" * 60
    print(f"\n{sep}")
    print(f"LX数据验证  {'+'.join(periods)}  {datetime.now():%Y-%m-%d %H:%M:%S}")
    print(sep)
    if not all_alerts:
        print("✅ 无异常，所有检测通过")
    else:
        print(f"共 {len(all_alerts)} 条告警：")
        for period in periods:
            month_alerts = per_month_alerts[period]
            print(f"\n【{period}】{len(month_alerts)} 条")
            for a in month_alerts:
                print(f"  {a['message']}")
    print(sep)

    _last_alert_count = len(all_alerts)

    # Excel 输出到桌面（按锚定月命名）
    out_path = write_excel(all_alerts, anchor)
    print(f"\nExcel报告已写入桌面：{out_path.name}")


def main():
    arg = sys.argv[1] if len(sys.argv) > 1 else None
    run(arg)
    # 告警视为正常产出，不阻断操作流程；仅当致命错误（如DB缺失）才 exit(1)
    sys.exit(1 if _fatal_error else 0)


if __name__ == "__main__":
    main()
