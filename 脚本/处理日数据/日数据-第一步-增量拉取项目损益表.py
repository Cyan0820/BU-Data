"""
日数据-第零步-增量拉取项目损益表.py
====================================
通过 FBI ChatBI API (source_id=75358291) 增量拉取项目损益表数据，
保存到 /Users/yuqingchen/Desktop/LX系统化/输入/system/日数据/项目损益表数据源/

过滤条件：
  - 一级科目名称 in ['活跃账号','新增账号','买量新增账号','流水','财务流水','买量成本']
  - 数据口径 in [空, '不递延理论值', '买量补差']
  - 是否国服=是 时取币种=人民币；是否国服=否 时取币种=美元

字段映射：
  - 游戏      ← 经分游戏名称
  - 指标      ← 一级科目名称
  - 金额      → 数值

输出格式：宽表（游戏/地区/平台/渠道/指标 + 日期列），命名 YYYYMMDD-YYYYMMDD.xlsx

最新日期检测：
  - 直接读取 日数据-第五步-合并处理结果.parquet 的「日期」列取最大值作为 max_date
    （比逐个翻 xlsx 多 sheet 的列名更稳，且与下游已用数据保持一致）
  - 起始查询日 = max_date + 1（不再补 max_date 当天，避免重复拉取）
  - LOOKBACK_DAYS：可选向前回看 N 天进行回填（去重通过覆盖集兜底）
"""

import json, re, os, time, io
import requests
import pandas as pd
from pathlib import Path
from datetime import datetime, timedelta, date

# ── 配置 ──────────────────────────────────────────────────────────────────────
OUTPUT_DIR    = '/Users/yuqingchen/Desktop/LX系统化/输入/system/日数据/项目损益表数据源'
STEP5_PARQUET = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-合并处理结果.parquet'
CRED_FILE     = Path.home() / '.openclaw' / 'fbi_access_token.json'
FBI_SERVER    = 'https://fbi.alibaba-inc.com'
PROXIES       = {'http': None, 'https': None}
SOURCE_ID     = '76049189'
MAX_POLL_SEC  = 900   # 最多等 15 分钟
POLL_INTERVAL = 5
LOOKBACK_DAYS = 0     # 不回看，仅从最新日期的下一天开始查
CHUNK_DAYS    = 7     # FBI 单次查询最大天数（超出自动分块）

SUBJECTS      = ['活跃账号', '新增账号', '买量新增账号', '流水', '财务流水', '买量成本']
DATA_SCOPES   = ['', '不递延理论值', '买量补差']

ID_COLS       = ['游戏', '地区', '平台', '渠道', '指标']
WEEKDAY_ZH    = ['星期一', '星期二', '星期三', '星期四', '星期五', '星期六', '星期日']

# ── FBI ChatBI 封装 ────────────────────────────────────────────────────────────
HDR = {'Content-Type': 'application/x-www-form-urlencoded'}


def load_creds():
    data = json.loads(CRED_FILE.read_text(encoding='utf-8'))
    return {
        'app_name':     data['fbi_app_name'],
        'app_secret':   data['fbi_app_secret'],
        'emp_id':       str(data['fbi_emp_id']),
        'assistant_id': data['fbi_assistant_id'],
    }


def _post(url, data):
    r = requests.post(url, headers=HDR, data=data, proxies=PROXIES, timeout=30)
    r.raise_for_status()
    return r.json()


def create_session(creds, app_param):
    r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/createSession', {
        'createSessionParam': json.dumps({
            'assistantId': creds['assistant_id'],
            'name': f'日数据增量_{datetime.now().strftime("%H%M%S")}',
            'empId': creds['emp_id'],
            'needCheckPermission': 'false',
        }),
        'appParam': app_param,
    })
    return r['returnValue']


def get_agent(creds, app_param):
    r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/queryAssistantAgent', {
        'assistantId': creds['assistant_id'], 'appParam': app_param,
    })
    agents = r.get('returnValue', [])
    return next((a['agentId'] for a in agents if 'analysis' in a['agentId']), agents[0]['agentId'])


def submit_query(creds, app_param, session_id, agent_id, question):
    r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/createChat', {
        'createChatParam': json.dumps({
            'sessionId': session_id,
            'customAgentId': agent_id,
            'question': question,
            'empId': creds['emp_id'],
            'parentMessageId': '',
            'deepThinkMode': 'false',
            'notUseWebSearchTool': 'true',
            'notUseClarifyTool': 'true',
        }),
        'appParam': app_param,
    })
    return r['returnValue']['answerMessageId']


def poll_result(creds, app_param, msg_id):
    start = time.time()
    while time.time() - start < MAX_POLL_SEC:
        time.sleep(POLL_INTERVAL)
        r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/queryUpdateChat', {
            'queryUpdateChatParam': json.dumps({'updateMessageId': msg_id, 'empId': creds['emp_id']}),
            'appParam': app_param,
        })
        rv = r.get('returnValue') or {}
        if rv.get('status') in ('SUCCESS', 'FAILED') or rv.get('finalize'):
            return rv.get('finalAnswer', '')
        elapsed = int(time.time() - start)
        if elapsed % 30 == 0:
            print(f'  等待中... {elapsed}s', flush=True)
    raise TimeoutError(f'超时 ({MAX_POLL_SEC}s)')


# ── 查询 ───────────────────────────────────────────────────────────────────────
def query_range(creds, app_param, start_dt, end_dt):
    """查询一个日期段，返回 finalAnswer 字符串"""
    subjects_str = '、'.join(SUBJECTS)
    scopes_str   = '空、不递延理论值、买量补差'
    start_s = start_dt.strftime('%Y年%m月%d日')
    end_s   = end_dt.strftime('%Y年%m月%d日')

    question = (
        f'请使用source_id为{SOURCE_ID}的数据集，'
        f'查询{start_s}到{end_s}的数据，'
        f'筛选条件：一级科目名称在[{subjects_str}]范围内，'
        f'且数据口径为空（NULL或空字符串）或数据口径为"不递延理论值"或数据口径为"买量补差"，'
        f'且（是否国服为"是"时币种为"人民币"，是否国服为"否"时币种为"美元"），'
        f'且ds字段取最大值（最新分区）；'
        f'按日期、经分游戏名称、地区、平台、渠道、一级科目名称分组，'
        f'展示金额之和，不限制行数，'
        f'以CSV格式返回，第一行为列名，列名分别是：日期,游戏,地区,平台,渠道,指标,金额，不要其他内容'
    )

    session_id = create_session(creds, app_param)
    agent_id   = get_agent(creds, app_param)
    msg_id     = submit_query(creds, app_param, session_id, agent_id, question)
    print(f'  查询已提交，msg_id={msg_id[:16]}')
    return poll_result(creds, app_param, msg_id)


# ── 解析 FBI 返回 ──────────────────────────────────────────────────────────────
def _try_parse_date(s):
    """尝试多种日期格式解析，返回 date 或 None"""
    if pd.isna(s):
        return None
    s = str(s).strip()
    for fmt in ['%Y-%m-%d', '%Y/%m/%d', '%Y%m%d',
                '%Y年%m月%d日', '%Y年%-m月%-d日',
                '%m/%d/%Y', '%d/%m/%Y']:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    # 最后用 pandas 试
    try:
        return pd.to_datetime(s).date()
    except Exception:
        return None


def parse_answer(answer):
    """
    从 finalAnswer 解析出 long-format DataFrame。
    优先 CSV 解析（以逗号分隔），失败则用 markdown 表格解析。
    """
    # 保存原始答案到临时文件，方便调试
    debug_path = '/tmp/fbi_last_answer.txt'
    try:
        Path(debug_path).write_text(answer, encoding='utf-8')
    except Exception:
        pass

    # 去掉 markdown 代码块包裹
    clean = re.sub(r'```[^\n]*\n?', '', answer).strip()
    lines = clean.splitlines()

    # ① 尝试 CSV 解析（逗号分隔，且包含预期列名）
    csv_start = None
    for i, line in enumerate(lines):
        if '日期' in line and '游戏' in line and ',' in line:
            csv_start = i
            break

    if csv_start is not None:
        csv_text = '\n'.join(lines[csv_start:])
        try:
            df = pd.read_csv(io.StringIO(csv_text))
            df.columns = [c.strip() for c in df.columns]
            if '日期' in df.columns and '游戏' in df.columns:
                print(f'  CSV 解析成功，共 {len(df)} 行')
                print(f'  列名: {list(df.columns)}')
                if len(df) > 0:
                    print(f'  日期样本: {df["日期"].head(3).tolist()}')
                return df
        except Exception as e:
            print(f'  CSV 解析异常: {e}')

    # ② markdown 表格解析
    print('  尝试 markdown 表格解析...')
    rows = []
    header = None
    for line in lines:
        line = line.strip()
        if not line.startswith('|'):
            continue
        cells = [c.strip() for c in line.strip('|').split('|')]
        if all(re.match(r'^[-:]+$', c) for c in cells if c):
            continue
        if header is None:
            header = cells
        else:
            rows.append(dict(zip(header, cells)))

    if rows and header:
        df = pd.DataFrame(rows)
        print(f'  Markdown 解析成功，共 {len(df)} 行')
        print(f'  列名: {list(df.columns)}')
        if len(df) > 0:
            print(f'  日期样本: {df.iloc[:3, 0].tolist() if "日期" not in df.columns else df["日期"].head(3).tolist()}')
        return df

    print('  ⚠️ 解析失败，原始返回（前 800 字符）:')
    print(answer[:800])
    return pd.DataFrame()


# ── 数据处理 ───────────────────────────────────────────────────────────────────
def process_df(df):
    """清洗、取反买量成本（变正数）、确保数值型、统一日期类型"""
    df = df.copy()
    df.columns = [c.strip() for c in df.columns]

    df['金额'] = pd.to_numeric(df['金额'], errors='coerce').fillna(0)

    # 日期：多格式尝试解析
    df['日期_parsed'] = df['日期'].apply(_try_parse_date)
    failed = df['日期_parsed'].isna().sum()
    if failed > 0:
        print(f'  ⚠️ 日期解析失败 {failed} 行（已丢弃），样本: {df.loc[df["日期_parsed"].isna(), "日期"].head(3).tolist()}')
    df = df[df['日期_parsed'].notna()].copy()
    df['日期'] = pd.to_datetime(df['日期_parsed'])
    df = df.drop(columns=['日期_parsed'])

    # 补齐 ID 列的 NaN（避免 groupby 丢弃）
    for col in ['地区', '平台', '渠道']:
        if col in df.columns:
            df[col] = df[col].fillna('')
        else:
            df[col] = ''

    print(f'  process_df 完成，{len(df)} 行有效数据')
    return df


# ── 宽表转换 ───────────────────────────────────────────────────────────────────
def to_wide(df):
    """long → wide，列名格式 YYYYMMDD(星期X)"""
    def date_col(dt):
        return f"{dt.strftime('%Y%m%d')}({WEEKDAY_ZH[dt.weekday()]})"

    dates = sorted(df['日期'].dt.normalize().unique(), reverse=True)
    pivot = df.pivot_table(
        index=ID_COLS,
        columns='日期',
        values='金额',
        aggfunc='sum',
    ).reset_index()
    # 统一列名为字符串
    pivot.columns = [c if isinstance(c, str) else date_col(c) for c in pivot.columns]
    date_cols_ordered = [date_col(d) for d in dates if date_col(d) in pivot.columns]
    return pivot[ID_COLS + date_cols_ordered]


# ── 最新日期检测（直接读 第五步 parquet 的日期列）──────────────────────────────
def detect_max_date():
    """
    从 日数据-第五步-合并处理结果.parquet 读取「日期」列的最大值。
    这是下游已经成功处理过的最新日期，直接以此为增量起点最稳，
    无需再去解析源 xlsx 的多个 sheet 列名。
    """
    if not os.path.exists(STEP5_PARQUET):
        raise RuntimeError(f'找不到第五步 parquet：{STEP5_PARQUET}')
    df = pd.read_parquet(STEP5_PARQUET, columns=['日期'])
    s = pd.to_datetime(df['日期'], errors='coerce').dropna()
    if s.empty:
        raise RuntimeError(f'第五步 parquet 「日期」列为空：{STEP5_PARQUET}')
    max_date = s.max().date()
    print(f'第五步 parquet 最新日期: {max_date}')
    return max_date


def load_coverage(min_date=None):
    """
    读取现有 xlsx 全部 sheet，建立 (日期, 游戏, 地区, 平台, 渠道, 指标) 覆盖集。
    仅在回填模式（lookback>0）下使用，用于去重；min_date 限定只装入需要去重的日期。
    """
    coverage_set = set()
    files = [f for f in os.listdir(OUTPUT_DIR) if f.endswith('.xlsx') and not f.startswith('~')]
    print(f'回填模式：读取现有 {len(files)} 个 xlsx 建立覆盖集（min_date={min_date}）...')

    for fname in files:
        fpath = os.path.join(OUTPUT_DIR, fname)
        try:
            sheets = pd.read_excel(fpath, sheet_name=None)
        except Exception as e:
            print(f'  ⚠️ 跳过 {fname}: {e}')
            continue

        for sheet_name, df in sheets.items():
            date_cols = []
            for col in df.columns:
                m = re.match(r'^(\d{8})', str(col))
                if m:
                    try:
                        d = datetime.strptime(m.group(1), '%Y%m%d').date()
                        if min_date is None or d >= min_date:
                            date_cols.append((col, d))
                    except ValueError:
                        pass

            if not date_cols:
                continue

            id_cols_present = [c for c in ID_COLS if c in df.columns]
            if not id_cols_present:
                continue

            for col_name, d in date_cols:
                mask = df[col_name].notna()
                sub = df.loc[mask, id_cols_present]
                for _, row in sub.iterrows():
                    key = (
                        d,
                        str(row.get('游戏', '') or ''),
                        str(row.get('地区', '') or ''),
                        str(row.get('平台', '') or ''),
                        str(row.get('渠道', '') or ''),
                        str(row.get('指标', '') or ''),
                    )
                    coverage_set.add(key)

    print(f'  覆盖集大小: {len(coverage_set)} 条')
    return coverage_set


# ── 文件保存 ───────────────────────────────────────────────────────────────────
def save_wide_excel(wide_df, start_dt, end_dt):
    fname = f"{start_dt.strftime('%Y%m%d')}-{end_dt.strftime('%Y%m%d')}.xlsx"
    fpath = os.path.join(OUTPUT_DIR, fname)
    wide_df.to_excel(fpath, index=False, engine='openpyxl')
    print(f'✅ 已保存: {fpath}  ({len(wide_df)} 行)')
    return fpath


# ── 主流程 ─────────────────────────────────────────────────────────────────────
def main():
    import sys
    lookback = LOOKBACK_DAYS
    for arg in sys.argv[1:]:
        if arg.startswith('--backfill'):
            parts = arg.split('=') if '=' in arg else ['--backfill', sys.argv[sys.argv.index(arg) + 1] if sys.argv.index(arg) + 1 < len(sys.argv) else '30']
            try:
                lookback = int(parts[-1])
            except ValueError:
                lookback = 30
            print(f'[回填模式] 回看 {lookback} 天')

    creds     = load_creds()
    app_param = json.dumps({'appName': creds['app_name'], 'appSecret': creds['app_secret']})

    # 1. 直接读第五步 parquet 的最新日期
    max_date = detect_max_date()

    today     = datetime.today().date()
    yesterday = today - timedelta(days=1)

    # 2. 查询范围：起始 = max_date + 1（不再补 max_date 当天），回填时再向前推 lookback 天
    query_start = max_date + timedelta(days=1) - timedelta(days=lookback)
    query_end   = yesterday

    if query_start > query_end:
        print(f'✅ 数据已是最新（第五步覆盖到 {max_date}），无需拉取')
        return

    # 3. 仅回填模式（lookback>0）需要建立覆盖集去重；纯增量直接以空集兜底
    coverage_set = load_coverage(min_date=query_start) if lookback > 0 else set()

    total_days = (query_end - query_start).days + 1
    n_chunks   = (total_days + CHUNK_DAYS - 1) // CHUNK_DAYS
    print(f'查询范围: {query_start} → {query_end}（共 {total_days} 天，分 {n_chunks} 批）')

    # 4. 分块查询并合并（失败自动重试 3 次）
    all_dfs = []
    chunk_start = query_start
    chunk_num   = 1
    MAX_RETRIES = 3
    while chunk_start <= query_end:
        chunk_end = min(chunk_start + timedelta(days=CHUNK_DAYS - 1), query_end)
        print(f'\n第 {chunk_num}/{n_chunks} 批: {chunk_start} → {chunk_end}')
        df_chunk = pd.DataFrame()
        for attempt in range(1, MAX_RETRIES + 1):
            if attempt > 1:
                wait = 10 * attempt
                print(f'  第 {attempt} 次重试（等待 {wait}s）...')
                time.sleep(wait)
            try:
                answer = query_range(creds, app_param, chunk_start, chunk_end)
                df_chunk = parse_answer(answer)
                if not df_chunk.empty:
                    df_chunk = process_df(df_chunk)
                if not df_chunk.empty:
                    break
                print(f'  ⚠️ 第 {attempt} 次返回空数据')
            except Exception as e:
                print(f'  ⚠️ 第 {attempt} 次异常: {e}')
        if not df_chunk.empty:
            all_dfs.append(df_chunk)
        else:
            print(f'  ❌ {MAX_RETRIES} 次均未获取到数据，跳过本批')
        chunk_start = chunk_end + timedelta(days=1)
        chunk_num  += 1

    if not all_dfs:
        print('⚠️ 所有分块均无有效数据')
        return
    df = pd.concat(all_dfs, ignore_index=True)
    if df.empty:
        print('⚠️ process_df 后无有效数据')
        return

    # 5. 去重：仅保留 coverage_set 中不存在的 (日期, 游戏, 地区, 平台, 渠道, 指标)
    #    （纯增量模式 coverage_set 为空集，相当于不去重直接全部保存）
    def not_covered(row):
        key = (
            row['日期'].date(),
            str(row.get('游戏', '')),
            str(row.get('地区', '')),
            str(row.get('平台', '')),
            str(row.get('渠道', '')),
            str(row.get('指标', '')),
        )
        return key not in coverage_set

    mask = df.apply(not_covered, axis=1)
    new_rows = df[mask].copy()
    print(f'新增记录: {mask.sum()} 行（去重后，共 {len(df)} 行中）')

    if new_rows.empty:
        print('✅ 无新数据（所有记录已在现有文件中覆盖）')
        return

    # 6. 分开保存：真正新日期 vs 回看期遗漏补充
    new_date_rows = new_rows[new_rows['日期'].dt.date > max_date]
    gap_rows      = new_rows[new_rows['日期'].dt.date <= max_date]

    if not new_date_rows.empty:
        wide = to_wide(new_date_rows)
        actual_dates = new_date_rows['日期'].dt.date
        save_wide_excel(wide, actual_dates.min(), actual_dates.max())

    if not gap_rows.empty:
        print(f'  发现 {len(gap_rows)} 行遗漏游戏数据（回看期 {max_date - timedelta(days=lookback)} ~ {max_date}）')
        wide_gap = to_wide(gap_rows)
        gap_dates = gap_rows['日期'].dt.date
        fname = f"补充_{gap_dates.min().strftime('%Y%m%d')}-{gap_dates.max().strftime('%Y%m%d')}.xlsx"
        fpath = os.path.join(OUTPUT_DIR, fname)
        wide_gap.to_excel(fpath, index=False, engine='openpyxl')
        print(f'✅ 已保存补充文件: {fpath}  ({len(wide_gap)} 行)')


if __name__ == '__main__':
    main()
