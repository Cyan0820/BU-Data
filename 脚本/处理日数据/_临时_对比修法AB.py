"""
_临时_对比修法AB.py
====================
对比两种修法把买量成本/买量新增账号拉回来的效果。

预期(基于 distinct shape 探测):
  - 买量新增账号: 应剩 43 行(国服+人民币),金额合计 871.00
  - 买量成本:    应剩 81 行,金额合计 -43,593.28

修法 A:加一句 NaN 处理提示,其他不变
修法 B:把过滤逻辑改成 NL 描述,明令"不要先全量再 pandas 过滤"

落盘:
  /tmp/fbi_fix_A.txt    修法 A 的 finalAnswer
  /tmp/fbi_fix_B.txt    修法 B 的 finalAnswer
"""

import json, time, io, re
from pathlib import Path
from datetime import datetime, timedelta
import requests
import pandas as pd

CRED = json.loads((Path.home()/'.openclaw'/'fbi_access_token.json').read_text(encoding='utf-8'))
FBI = 'https://fbi.alibaba-inc.com'
HDR = {'Content-Type':'application/x-www-form-urlencoded'}
PRX = {'http':None,'https':None}
app_param = json.dumps({'appName':CRED['fbi_app_name'],'appSecret':CRED['fbi_app_secret']})

DATASET_ID   = 68280219
DATASET_NAME = 'fdp_fdp_output_lxfdw_sum'
SUBJECTS = ['活跃账号','新增账号','买量新增账号','流水','财务流水','买量成本']
ATTACHMENTS = [{'type':'inner_resource','subType':'dataset',
                'resourceId':str(DATASET_ID),'name':DATASET_NAME}]

target = (datetime.today() - timedelta(days=2)).date()
target_s = target.strftime('%Y年%m月%d日')

# ── 修法 A:加 NaN 提示 ───────────────────────────────────────────────────────
QUESTION_A = (
    f'【强制配方】\n'
    f'数据集 {DATASET_NAME} (dataset_id={DATASET_ID})\n'
    f'查询日期: {target_s}\n'
    f'筛选:\n'
    f'  1. 一级科目名称 ∈ [{",".join(SUBJECTS)}]\n'
    f'  2. 数据口径 ∈ [空字符串, "不递延理论值", "买量补差"]\n'
    f'     【重要】"数据口径"字段在 dataset 里可能是 NaN/None,'
    f'请在 pandas 过滤前先 df["数据口径"] = df["数据口径"].fillna(""),'
    f'然后再用 isin 匹配,否则 NaN 行会被错误过滤掉。\n'
    f'  3. 是否国服="是"时 币种="人民币";否则 币种="美元"\n'
    f'  4. ds 取最大值\n\n'
    f'分组: 日期、经分游戏名称、地区、平台、渠道、一级科目名称\n'
    f'指标: SUM(金额)\n\n'
    f'CSV 输出: 日期,游戏,地区,平台,渠道,指标,金额\n'
    f'不要解释,不要 markdown。'
)

# ── 修法 B:禁止后过滤,过滤逻辑写成 NL ────────────────────────────────────
QUESTION_B = (
    f'数据集 {DATASET_NAME} (dataset_id={DATASET_ID})。\n\n'
    f'请直接通过 数据查询(queries=[...]) 工具一次性查询并返回结果。\n'
    f'【禁止】先取全量数据再用 pandas 做 isin/筛选;\n'
    f'【要求】把所有过滤条件直接写进 query 字符串中,让 ChatBI 工具内部完成。\n\n'
    f'查询逻辑:\n'
    f'在 {target_s} 当天(ds 最新分区),\n'
    f'同时满足:\n'
    f'  · 一级科目名称 属于 ["活跃账号","新增账号","买量新增账号","流水","财务流水","买量成本"] 之一,\n'
    f'  · 数据口径 属于 ["不递延理论值","买量补差",空字符串(包括 NaN)] 之一,\n'
    f'  · 且 (是否国服="是" 且 币种="人民币") 或 (是否国服="否" 且 币种="美元"),\n'
    f'按 日期、经分游戏名称、地区、平台、渠道、一级科目名称 分组,求 金额 之和。\n\n'
    f'必要时可以拆分成多个 query(例如国服一次、海外一次),但每个 query 都要把过滤条件写完整。\n\n'
    f'最终把结果合并,CSV 输出: 日期,游戏,地区,平台,渠道,指标,金额\n'
    f'不要解释,不要 markdown,只要 CSV。'
)


def post(url, d):
    return requests.post(url, headers=HDR, data=d, proxies=PRX, timeout=30).json()


def run(label, question, dump_path):
    print(f'\n========== 修法 {label} ==========')
    r = post(f'{FBI}/ai/FbiOpenChatBiAction/createSession', {
        'createSessionParam': json.dumps({
            'assistantId': CRED['fbi_assistant_id'],
            'name': f'fix_{label}_{datetime.now().strftime("%H%M%S")}',
            'empId': str(CRED['fbi_emp_id']),
            'needCheckPermission':'false',
        }),
        'appParam': app_param,
    })
    sid = r['returnValue']

    r = post(f'{FBI}/ai/FbiOpenChatBiAction/createChat', {
        'createChatParam': json.dumps({
            'sessionId': sid, 'customAgentId':'askData',
            'question': question, 'empId': str(CRED['fbi_emp_id']),
            'parentMessageId':'', 'deepThinkMode':'false',
            'notUseWebSearchTool':'true', 'notUseClarifyTool':'true',
            'attachments': ATTACHMENTS,
        }, ensure_ascii=False),
        'appParam': app_param,
    })
    mid = r['returnValue']['answerMessageId']
    print(f'  msg_id={mid[:16]}')

    start = time.time(); last=None; i=0
    while time.time()-start < 600:
        time.sleep(3); i+=1
        rr = post(f'{FBI}/ai/FbiOpenChatBiAction/queryUpdateChat', {
            'queryUpdateChatParam': json.dumps({'updateMessageId':mid,'empId':str(CRED['fbi_emp_id'])}),
            'appParam': app_param,
        })
        rv = rr.get('returnValue') or {}
        last = rv
        if rv.get('finalize') or rv.get('status') in ('SUCCESS','FAILED'):
            print(f'  finalized at poll #{i} ({int(time.time()-start)}s)')
            break

    ans = (last or {}).get('finalAnswer','') or ''
    Path(dump_path).write_text(ans, encoding='utf-8')
    return ans


def analyze(label, ans):
    print(f'\n--- 修法 {label} 结果分析 ---')
    text = re.sub(r'```[^\n]*\n?', '', ans).strip()
    try:
        df = pd.read_csv(io.StringIO(text))
    except Exception as e:
        print(f'  ❌ CSV 解析失败: {e}')
        print(f'  原始: {ans[:300]}')
        return None
    df.columns = [c.strip() for c in df.columns]
    if '指标' not in df.columns or '金额' not in df.columns:
        print(f'  ❌ 列不对: {list(df.columns)}')
        return None
    df['金额'] = pd.to_numeric(df['金额'], errors='coerce').fillna(0)
    print(f'  总行数: {len(df)}')
    print(f'  各指标行数:')
    for k, v in df.groupby('指标').size().items():
        amt = df.loc[df['指标']==k, '金额'].sum()
        print(f'    {k:8s}: {v:4d} 行,  合计 {amt:>15,.2f}')

    # 重点看 买量成本 / 买量新增账号
    for tg, expected_rows, expected_amt in [
        ('买量新增账号', 43, 871.00),
        ('买量成本', 81, -43593.28),
    ]:
        sub = df[df['指标']==tg]
        n = len(sub)
        amt = sub['金额'].sum()
        ok = '✅' if (abs(amt-expected_amt)<10 and n>0) else '❌'
        print(f'  {ok} {tg}: 实际 {n} 行 / {amt:,.2f}  vs  预期 {expected_rows} 行 / {expected_amt:,.2f}')
    return df


def main():
    print(f'目标日期: {target_s}')
    print(f'预期: 买量新增账号 43 行 / 871.00,  买量成本 81 行 / -43,593.28')

    ans_a = run('A', QUESTION_A, '/tmp/fbi_fix_A.txt')
    ans_b = run('B', QUESTION_B, '/tmp/fbi_fix_B.txt')

    df_a = analyze('A', ans_a)
    df_b = analyze('B', ans_b)


if __name__ == '__main__':
    main()
