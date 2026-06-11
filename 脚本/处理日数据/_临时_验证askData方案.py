"""
_临时_验证askData方案.py
========================
方案 0 验证:对比当前 analysis 技能 + 自由 NL question 的现状,本脚本改三件事:
  1. customAgentId 从 analysis 换成 askData(快速问数,专门"取数")
  2. deepThinkMode = false(关闭深度思考,askData 设计上不需要)
  3. question 钉死数据集 ID + 字段 ID 对应关系(从上次 think 字段挖出的配方)
     + attachments 双保险(按 3.2.4 数据报告的格式传)

期望:
  - poll 轮数从上百轮降到几十轮内 finalize
  - think 字段里没有"换 dataset 重试"的迭代
  - originalData.sqlDatas[-1].rows 直接拿到结构化数据
  - finalAnswer CSV 列结构正确

落盘:
  - /tmp/fbi_askdata_polls.jsonl      每轮 poll 完整 rv
  - /tmp/fbi_askdata_final_rv.json    终态 rv
  - /tmp/fbi_askdata_think.md         think 字段内容(看 Agent 决策面是否被压扁)
  - /tmp/fbi_askdata_rows.json        originalData.sqlDatas[-1].rows
  - /tmp/fbi_askdata_finalanswer.txt  finalAnswer 文本
"""

import json, time
from pathlib import Path
from datetime import datetime, timedelta
import requests

# ── 配置 ───────────────────────────────────────────────────────────────────────
CRED_FILE     = Path.home() / '.openclaw' / 'fbi_access_token.json'
FBI_SERVER    = 'https://fbi.alibaba-inc.com'
PROXIES       = {'http': None, 'https': None}
REPORT_ID     = '1936429'
MAX_POLL_SEC  = 600   # askData 应该快,给 10 分钟够用
POLL_INTERVAL = 3

# 上次 think 里挖出的配方
DATASET_ID    = 68280219
DATASET_NAME  = 'fdp_fdp_output_lxfdw_sum'
FIELD_MAP = {
    'f_3':  '日期',
    'f_4':  '一级科目名称',
    'f_7':  '数据口径',
    'f_8':  '币种',
    'f_9':  '金额',
    'f_14': '是否国服',
    'f_20': '地区',
    'f_21': '平台',
    'f_22': '渠道',
    'f_24': '经分游戏名称',
}

SUBJECTS = ['活跃账号', '新增账号', '买量新增账号', '流水', '财务流水', '买量成本']

HDR = {'Content-Type': 'application/x-www-form-urlencoded'}

POLL_DUMP      = Path('/tmp/fbi_askdata_polls.jsonl')
FINAL_DUMP     = Path('/tmp/fbi_askdata_final_rv.json')
THINK_DUMP     = Path('/tmp/fbi_askdata_think.md')
ROWS_DUMP      = Path('/tmp/fbi_askdata_rows.json')
ANSWER_DUMP    = Path('/tmp/fbi_askdata_finalanswer.txt')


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
            'name': f'验证askData_{datetime.now().strftime("%H%M%S")}',
            'empId': creds['emp_id'],
            'needCheckPermission': 'false',
        }),
        'appParam': app_param,
    })
    return r['returnValue']


def submit_query(creds, app_param, session_id, agent_id, question, attachments):
    """
    与原脚本的关键差异:
      - customAgentId = askData
      - deepThinkMode = 'false'
      - 多传 attachments(数据集钉死)
    """
    create_chat_param = {
        'sessionId': session_id,
        'customAgentId': agent_id,          # ← askData
        'question': question,
        'empId': creds['emp_id'],
        'parentMessageId': '',
        'deepThinkMode': 'false',            # ← 关闭深度思考
        'notUseWebSearchTool': 'true',
        'notUseClarifyTool': 'true',
        'attachments': attachments,          # ← 钉死数据集
    }
    r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/createChat', {
        'createChatParam': json.dumps(create_chat_param, ensure_ascii=False),
        'appParam': app_param,
    })
    rv = r.get('returnValue') or {}
    if 'answerMessageId' not in rv:
        print(f'  ⚠️ createChat 异常返回: {json.dumps(r, ensure_ascii=False)[:500]}')
        raise RuntimeError(f'createChat 失败: {r.get("returnMessage")}')
    return rv['answerMessageId']


def poll_and_dump(creds, app_param, msg_id):
    POLL_DUMP.write_text('', encoding='utf-8')
    start = time.time()
    last_rv = None
    poll_idx = 0
    with POLL_DUMP.open('a', encoding='utf-8') as f:
        while time.time() - start < MAX_POLL_SEC:
            time.sleep(POLL_INTERVAL)
            poll_idx += 1
            r = _post(f'{FBI_SERVER}/ai/FbiOpenChatBiAction/queryUpdateChat', {
                'queryUpdateChatParam': json.dumps({
                    'updateMessageId': msg_id, 'empId': creds['emp_id'],
                }),
                'appParam': app_param,
            })
            rv = r.get('returnValue') or {}
            last_rv = rv
            f.write(json.dumps({
                'poll_idx': poll_idx,
                'elapsed': int(time.time() - start),
                'rv': rv,
            }, ensure_ascii=False) + '\n')
            f.flush()

            status   = rv.get('status') if isinstance(rv, dict) else None
            finalize = rv.get('finalize') if isinstance(rv, dict) else None
            print(f'  poll #{poll_idx}  elapsed={int(time.time()-start)}s  status={status}  finalize={finalize}')

            if status in ('SUCCESS', 'FAILED') or finalize:
                print(f'  ✅ 终态 finalize={finalize} status={status}')
                break

    FINAL_DUMP.write_text(json.dumps(last_rv, ensure_ascii=False, indent=2), encoding='utf-8')
    return last_rv, poll_idx, int(time.time() - start)


# ── 主流程 ─────────────────────────────────────────────────────────────────────
def main():
    creds     = load_creds()
    app_param = json.dumps({'appName': creds['app_name'], 'appSecret': creds['app_secret']})

    # 跟上次探测同一天,方便对比
    target = (datetime.today() - timedelta(days=2)).date()
    target_s = target.strftime('%Y年%m月%d日')

    # 钉死 dataset + field id,并在 NL 里复述一遍约束,降低 Agent 决策面
    subjects_str = '、'.join(SUBJECTS)
    field_lines = '\n'.join(f'    - {fid} → {name}' for fid, name in FIELD_MAP.items())

    question = (
        f'【强制配方,请严格按此执行,不要尝试其他数据集】\n'
        f'数据集: {DATASET_NAME} (dataset_id = {DATASET_ID})\n'
        f'字段ID映射:\n{field_lines}\n\n'
        f'查询日期: {target_s} (仅一天)\n'
        f'筛选条件:\n'
        f'  1. 一级科目名称(f_4) ∈ [{subjects_str}]\n'
        f'  2. 数据口径(f_7) ∈ [空字符串, "不递延理论值", "买量补差"]\n'
        f'  3. 是否国服(f_14)="是" 时 币种(f_8)="人民币";\n'
        f'     是否国服(f_14)="否" 时 币种(f_8)="美元"\n'
        f'  4. ds取最大值(最新分区)\n\n'
        f'分组: 日期、经分游戏名称、地区、平台、渠道、一级科目名称\n'
        f'指标: SUM(金额)\n\n'
        f'输出格式: CSV,第一行列名为 日期,游戏,地区,平台,渠道,指标,金额\n'
        f'不要任何额外解释、不要 markdown 表格,只要 CSV。'
    )

    # 按文档 3.2.4 的 attachments 格式
    attachments = [{
        'type': 'inner_resource',
        'subType': 'dataset',
        'resourceId': str(DATASET_ID),
        'name': DATASET_NAME,
    }]

    print(f'查询日期: {target}')
    print(f'技能: askData (快速问数)  深度思考: 关闭')
    print(f'数据集: {DATASET_NAME} (id={DATASET_ID})  字段 ID 已钉死\n')

    print(f'[1/3] 创建 session ...')
    session_id = create_session(creds, app_param)
    print(f'      session_id = {session_id}')

    print(f'[2/3] 提交查询 (agentId=askData) ...')
    try:
        msg_id = submit_query(creds, app_param, session_id, 'askData', question, attachments)
    except Exception as e:
        print(f'      ❌ 提交失败: {e}')
        print(f'      → askData 可能不接受当前 attachments 结构,或助手没绑定 askData 技能')
        return
    print(f'      msg_id = {msg_id}')

    print(f'[3/3] 轮询 ...')
    final_rv, n_polls, elapsed = poll_and_dump(creds, app_param, msg_id)

    # ── 结果摘要 ───────────────────────────────────────────────────────────────
    print(f'\n=== 结果摘要 ===')
    print(f'总轮数: {n_polls},  耗时: {elapsed}s')
    print(f'终态 status: {final_rv.get("status")}  finalize: {final_rv.get("finalize")}')

    # think
    think = final_rv.get('think', '') or ''
    THINK_DUMP.write_text(think, encoding='utf-8')
    n_steps = think.count('Step ')
    print(f'\nthink 字段: {len(think)} chars,  Step 数 = {n_steps}')
    print(f'  → 上次 analysis 用了至少 4 个 Step + 换数据集重试,本次 {n_steps} 个 Step')

    # finalAnswer
    ans = final_rv.get('finalAnswer', '') or ''
    ANSWER_DUMP.write_text(ans, encoding='utf-8')
    print(f'\nfinalAnswer: {len(ans)} chars')
    if ans:
        preview_lines = ans.strip().split('\n')[:6]
        print(f'  前几行:')
        for ln in preview_lines:
            print(f'    {ln[:120]}')

    # originalData.sqlDatas[-1].rows
    od = final_rv.get('originalData') or {}
    sql_datas = (od.get('general') or {}).get('sqlDatas') or []
    print(f'\noriginalData.general.sqlDatas: {len(sql_datas)} 条')
    if sql_datas:
        last = sql_datas[-1]
        rows = last.get('rows') or []
        cols = last.get('columns') or []
        print(f'  最后一条 summary: {last.get("summary", "")[:200]}')
        print(f'  列数: {len(cols)},  行数: {len(rows)}')
        if cols:
            print(f'  列名: {[c.get("dataIndex") for c in cols]}')
        if rows:
            print(f'  前 3 行:')
            for row in rows[:3]:
                print(f'    {row}')
        ROWS_DUMP.write_text(json.dumps({
            'columns': cols, 'rows': rows, 'summary': last.get('summary'),
        }, ensure_ascii=False, indent=2), encoding='utf-8')

    print(f'\n=== 落盘 ===')
    for p, label in [(POLL_DUMP, 'poll 全量'), (FINAL_DUMP, '终态 rv'),
                     (THINK_DUMP, 'think'), (ANSWER_DUMP, 'finalAnswer'),
                     (ROWS_DUMP, '结构化 rows')]:
        if p.exists():
            print(f'  {label:12s} → {p}  ({p.stat().st_size} bytes)')


if __name__ == '__main__':
    main()
