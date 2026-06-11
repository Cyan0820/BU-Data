"""
_临时_验证B模式多日.py
====================
B 模式在 2026-06-05 / 06-06 两天的稳定性验证。

判定标准:
  1. 6 个指标全齐 (硬指标,避免回归)
  2. 与对应日旧 xlsx 对比,倍率分布与 06-07 一致(同样是 2x/4x 主导)
     如果是这种倍率分布 → 旧 xlsx 这两天也是错的,B 持续给出"干净"数字
  3. 买量成本/买量新增账号在 CSV 里有数据
"""

import json, time, io, re, os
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
SUBJECTS     = ['活跃账号','新增账号','买量新增账号','流水','财务流水','买量成本']
ATTACHMENTS  = [{'type':'inner_resource','subType':'dataset',
                 'resourceId':str(DATASET_ID),'name':DATASET_NAME}]

XLSX_DIR = '/Users/yuqingchen/Desktop/LX系统化/输入/system/日数据/项目损益表数据源'
ID_COLS  = ['游戏','地区','平台','渠道','指标']

DATES = [
    (datetime.today() - timedelta(days=4)).date(),  # 2026-06-05
    (datetime.today() - timedelta(days=3)).date(),  # 2026-06-06
]


def question_B(target):
    target_s = target.strftime('%Y年%m月%d日')
    return (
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


def run_for_date(target):
    print(f'\n========== {target} ==========')
    r = post(f'{FBI}/ai/FbiOpenChatBiAction/createSession', {
        'createSessionParam': json.dumps({
            'assistantId': CRED['fbi_assistant_id'],
            'name': f'bmulti_{target}_{datetime.now().strftime("%H%M%S")}',
            'empId': str(CRED['fbi_emp_id']),
            'needCheckPermission':'false',
        }),
        'appParam': app_param,
    })
    sid = r['returnValue']
    r = post(f'{FBI}/ai/FbiOpenChatBiAction/createChat', {
        'createChatParam': json.dumps({
            'sessionId': sid, 'customAgentId':'askData',
            'question': question_B(target), 'empId': str(CRED['fbi_emp_id']),
            'parentMessageId':'', 'deepThinkMode':'false',
            'notUseWebSearchTool':'true', 'notUseClarifyTool':'true',
            'attachments': ATTACHMENTS,
        }, ensure_ascii=False),
        'appParam': app_param,
    })
    mid = r['returnValue']['answerMessageId']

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
            print(f'  finalized poll #{i}, {int(time.time()-start)}s')
            break

    ans = (last or {}).get('finalAnswer','') or ''
    dump = f'/tmp/fbi_bmode_{target.strftime("%Y%m%d")}.txt'
    Path(dump).write_text(ans, encoding='utf-8')
    return ans


def parse(ans):
    text = re.sub(r'```[^\n]*\n?', '', ans).strip()
    df = pd.read_csv(io.StringIO(text))
    df.columns = [c.strip() for c in df.columns]
    df['金额'] = pd.to_numeric(df['金额'], errors='coerce').fillna(0)
    for c in ID_COLS:
        if c not in df.columns: df[c] = ''
        df[c] = df[c].fillna('').astype(str)
    return df


def load_old_xlsx(target):
    s = target.strftime('%Y%m%d')
    files = []
    for fn in os.listdir(XLSX_DIR):
        if not fn.endswith('.xlsx') or fn.startswith('~'): continue
        m = re.match(r'^(?:补充_)?(\d{8})-(\d{8})\.xlsx$', fn)
        if not m: continue
        a, b = (datetime.strptime(g,'%Y%m%d').date() for g in m.groups())
        if a <= target <= b: files.append(fn)
    if not files: return None

    recs = []
    for fn in files:
        for sname, df in pd.read_excel(f'{XLSX_DIR}/{fn}', sheet_name=None).items():
            tc = next((c for c in df.columns if str(c).startswith(s)), None)
            if tc is None: continue
            present = [c for c in ID_COLS if c in df.columns]
            if len(present) < 5: continue
            sub = df[present + [tc]].rename(columns={tc:'金额_old'})
            sub['金额_old'] = pd.to_numeric(sub['金额_old'], errors='coerce')
            sub = sub[sub['金额_old'].notna()]
            recs.append(sub)
    if not recs: return None
    old = pd.concat(recs, ignore_index=True)
    for c in ID_COLS: old[c] = old[c].fillna('').astype(str)
    return old.groupby(ID_COLS, as_index=False)['金额_old'].sum()


def diagnose(target, df_new):
    print(f'\n--- {target} 诊断 ---')
    # 1. 指标完整性
    indicators = sorted(df_new['指标'].unique())
    missing = sorted(set(SUBJECTS) - set(indicators))
    print(f'  指标数: {len(indicators)} {indicators}')
    print(f'  {"✅ 6 个指标齐" if not missing else "❌ 漏指标:" + str(missing)}')

    # 2. 各指标行数/金额
    g = df_new.groupby('指标').agg(rows=('金额','size'), sum=('金额','sum'))
    print(g.to_string())

    # 3. vs 旧 xlsx
    old = load_old_xlsx(target)
    if old is None:
        print(f'  ⚠️ 没找到 {target} 的旧 xlsx,跳过对比')
        return
    new_agg = df_new.groupby(ID_COLS, as_index=False)['金额'].sum().rename(columns={'金额':'金额_new'})
    m = pd.merge(old, new_agg, on=ID_COLS, how='outer', indicator=True)
    both = m[m['_merge']=='both'].copy()
    only_old = (m['_merge']=='left_only').sum()
    only_new = (m['_merge']=='right_only').sum()
    print(f'\n  Key 覆盖: both={len(both)}, only_old={only_old}, only_new={only_new}')

    both = both[(both['金额_old']!=0) & (both['金额_new']!=0)]
    both['ratio'] = both['金额_old'] / both['金额_new']
    def bucket(r):
        if abs(r-1)<0.01: return '≈1 (一致)'
        if abs(r-2)<0.05: return '≈2'
        if abs(r-3)<0.05: return '≈3'
        if abs(r-4)<0.05: return '≈4'
        return f'其他'
    print(f'  倍率分布:')
    print(both['ratio'].apply(bucket).value_counts().to_string())


def main():
    print(f'B 模式多日验证 (日期: {[str(d) for d in DATES]})')
    for d in DATES:
        ans = run_for_date(d)
        try:
            df = parse(ans)
            diagnose(d, df)
        except Exception as e:
            print(f'  ❌ 解析失败: {e}\n  原始: {ans[:300]}')


if __name__ == '__main__':
    main()
