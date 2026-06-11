"""
_临时_探测FBI返回结构.py
========================
目的:确认 FBI ChatBI 的 returnValue 里有没有暴露生成的 SQL,以及在哪个字段。

策略:
  - 复用原脚本同样的鉴权/会话/提问流程,不改原脚本
  - 查询范围故意压到 1 天,跑得快
  - 每次 poll 拿到的 rv 整包 dump 到 jsonl,终态 rv 单独存一份 json
  - 同时打印 top-level keys 和 (递归) 所有疑似含 sql 字样的 key/value 摘要

dump 路径:
  - /tmp/fbi_probe_polls.jsonl      每次 poll 的完整 rv
  - /tmp/fbi_probe_final_rv.json    终态 rv
  - /tmp/fbi_probe_sql_hits.txt     递归搜索到的疑似 SQL 字段

用完确认字段后即可删除本文件。
"""

import json, time, re
from pathlib import Path
from datetime import datetime, timedelta
import requests

# ── 与原脚本保持一致 ───────────────────────────────────────────────────────────
CRED_FILE     = Path.home() / '.openclaw' / 'fbi_access_token.json'
FBI_SERVER    = 'https://fbi.alibaba-inc.com'
PROXIES       = {'http': None, 'https': None}
REPORT_ID     = '1936429'
MAX_POLL_SEC  = 900
POLL_INTERVAL = 5

SUBJECTS    = ['活跃账号', '新增账号', '买量新增账号', '流水', '财务流水', '买量成本']

HDR = {'Content-Type': 'application/x-www-form-urlencoded'}

POLL_DUMP   = Path('/tmp/fbi_probe_polls.jsonl')
FINAL_DUMP  = Path('/tmp/fbi_probe_final_rv.json')
HITS_DUMP   = Path('/tmp/fbi_probe_sql_hits.txt')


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
            'name': f'探测SQL_{datetime.now().strftime("%H%M%S")}',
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
            'deepThinkMode': 'true',
            'notUseWebSearchTool': 'true',
            'notUseClarifyTool': 'true',
        }),
        'appParam': app_param,
    })
    return r['returnValue']['answerMessageId']


def poll_and_dump(creds, app_param, msg_id):
    """轮询并把每次 rv 写到 jsonl,终态 rv 单独存一份。"""
    POLL_DUMP.write_text('', encoding='utf-8')  # 清空
    start = time.time()
    last_rv = None
    poll_idx = 0
    with POLL_DUMP.open('a', encoding='utf-8') as f:
        while time.time() - start < MAX_POLL_SEC:
            time.sleep(POLL_INTERVAL)
            poll_idx += 1
            r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/queryUpdateChat', {
                'queryUpdateChatParam': json.dumps({'updateMessageId': msg_id, 'empId': creds['emp_id']}),
                'appParam': app_param,
            })
            rv = r.get('returnValue') or {}
            last_rv = rv
            # 每次 poll 整包落盘
            f.write(json.dumps({
                'poll_idx': poll_idx,
                'elapsed': int(time.time() - start),
                'top_keys': sorted(list(rv.keys())) if isinstance(rv, dict) else None,
                'rv': rv,
            }, ensure_ascii=False) + '\n')
            f.flush()

            status = rv.get('status') if isinstance(rv, dict) else None
            finalize = rv.get('finalize') if isinstance(rv, dict) else None
            print(f'  poll #{poll_idx}  elapsed={int(time.time()-start)}s  status={status}  finalize={finalize}  top_keys={sorted(list(rv.keys())) if isinstance(rv, dict) else "-"}')

            if status in ('SUCCESS', 'FAILED') or finalize:
                break

    FINAL_DUMP.write_text(json.dumps(last_rv, ensure_ascii=False, indent=2), encoding='utf-8')
    return last_rv


# ── 递归搜 SQL 字段 ────────────────────────────────────────────────────────────
SQL_KEY_HINTS = ['sql', 'query', 'executedsql', 'sqlcontent', 'sqllist', 'sqlinfo']
SQL_VAL_HINTS = re.compile(r'\b(select|with)\b.*\bfrom\b', re.IGNORECASE | re.DOTALL)


def recursive_sql_search(obj, path='$', hits=None):
    if hits is None:
        hits = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            kl = str(k).lower()
            sub_path = f'{path}.{k}'
            if any(h in kl for h in SQL_KEY_HINTS):
                preview = json.dumps(v, ensure_ascii=False)[:300] if not isinstance(v, str) else v[:300]
                hits.append(('KEY_MATCH', sub_path, preview))
            if isinstance(v, str) and SQL_VAL_HINTS.search(v):
                hits.append(('VAL_MATCH', sub_path, v[:300]))
            recursive_sql_search(v, sub_path, hits)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            recursive_sql_search(v, f'{path}[{i}]', hits)
    elif isinstance(obj, str) and SQL_VAL_HINTS.search(obj):
        hits.append(('VAL_MATCH', path, obj[:300]))
    return hits


# ── 主流程 ─────────────────────────────────────────────────────────────────────
def main():
    creds     = load_creds()
    app_param = json.dumps({'appName': creds['app_name'], 'appSecret': creds['app_secret']})

    # 只查 1 天,节省时间
    target = (datetime.today() - timedelta(days=2)).date()
    subjects_str = '、'.join(SUBJECTS)
    s = target.strftime('%Y年%m月%d日')
    question = (
        f'请使用FBI报表ID为{REPORT_ID}的报表,'
        f'查询{s}到{s}的数据,'
        f'筛选条件:一级科目名称在[{subjects_str}]范围内,'
        f'且数据口径为空(NULL或空字符串)或数据口径为"不递延理论值"或数据口径为"买量补差",'
        f'且(是否国服为"是"时币种为"人民币",是否国服为"否"时币种为"美元"),'
        f'且ds字段取最大值(最新分区);'
        f'按日期、经分游戏名称、地区、平台、渠道、一级科目名称分组,'
        f'展示金额之和,不限制行数,'
        f'以CSV格式返回,第一行为列名,列名分别是:日期,游戏,地区,平台,渠道,指标,金额,不要其他内容'
    )

    print(f'[1/3] 创建 session ...')
    session_id = create_session(creds, app_param)
    print(f'      session_id = {session_id}')

    print(f'[2/3] 获取 agent ...')
    agent_id = get_agent(creds, app_param)
    print(f'      agent_id = {agent_id}')

    print(f'[3/3] 提交查询 (单日 {target}) ...')
    msg_id = submit_query(creds, app_param, session_id, agent_id, question)
    print(f'      msg_id = {msg_id}')

    print(f'\n开始轮询,所有 rv 落盘到 {POLL_DUMP} ...')
    final_rv = poll_and_dump(creds, app_param, msg_id)

    print(f'\n=== 终态 rv top-level keys ===')
    if isinstance(final_rv, dict):
        for k in sorted(final_rv.keys()):
            v = final_rv[k]
            if isinstance(v, (dict, list)):
                preview = f'<{type(v).__name__} len={len(v)}>'
            else:
                sv = str(v)
                preview = sv[:120] + ('...' if len(sv) > 120 else '')
            print(f'  {k}: {preview}')
    print(f'终态 rv 已存 → {FINAL_DUMP}')

    # 递归扫所有 poll 里的疑似 SQL 字段
    print(f'\n=== 递归搜索所有 poll 中疑似 SQL 字段 ===')
    all_hits = []
    seen = set()
    with POLL_DUMP.open('r', encoding='utf-8') as f:
        for line in f:
            try:
                rec = json.loads(line)
            except Exception:
                continue
            hits = recursive_sql_search(rec.get('rv'), path=f'$poll[{rec["poll_idx"]}].rv')
            for tag, p, preview in hits:
                key = (tag, p, preview[:80])
                if key in seen:
                    continue
                seen.add(key)
                all_hits.append((tag, p, preview))

    if all_hits:
        with HITS_DUMP.open('w', encoding='utf-8') as f:
            for tag, p, preview in all_hits:
                f.write(f'[{tag}] {p}\n  {preview}\n\n')
        print(f'  命中 {len(all_hits)} 处,详见 {HITS_DUMP}')
        for tag, p, preview in all_hits[:10]:
            print(f'  [{tag}] {p}')
            print(f'     {preview[:200]}')
    else:
        print('  ⚠️ 没有命中任何 SQL 字段或 SQL 字符串。')
        print('     → 走路径 B(让 Agent 在 finalAnswer 里附 SQL)更可行。')


if __name__ == '__main__':
    main()
