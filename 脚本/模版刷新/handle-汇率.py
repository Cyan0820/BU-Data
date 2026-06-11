"""
handle-汇率.py
==============
通过 FBI ChatBI API 查询数据集 1797911 的月度美元汇率，
自动将缺失或公式行更新到 handle-汇率.xlsx。

凭据读取顺序（优先级从高到低）：
  1. ~/.openclaw/fbi_access_token.json
  2. 内置默认值（chatbi_personal）

运行方式：python handle-汇率.py
"""

import json
import os
import time
import requests
import openpyxl
from pathlib import Path
from datetime import datetime


# ──────────────────────────────────────────────
# 配置
# ──────────────────────────────────────────────
EXCEL_PATH = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'
SHEET_NAME = '使用'

FBI_SERVER   = 'https://fbi.alibaba-inc.com'
PROXIES      = {'http': None, 'https': None}   # 绕过内网代理
MAX_POLL_SEC = 600   # 最长等待 10 分钟
POLL_INTERVAL = 5    # 每 5 秒轮询一次

# 查询报表/数据集 ID
SOURCE_ID = '1797911'

# ──────────────────────────────────────────────
# 凭据加载
# ──────────────────────────────────────────────
def load_credentials() -> dict:
    token_file = Path.home() / '.openclaw' / 'fbi_access_token.json'
    if token_file.exists():
        data = json.loads(token_file.read_text(encoding='utf-8'))
        return {
            'app_name':    data.get('fbi_app_name',    'chatbi_personal'),
            'app_secret':  data.get('fbi_app_secret',  ''),
            'emp_id':      str(data.get('fbi_emp_id',  '')),
            'assistant_id': data.get('fbi_assistant_id', 'a61da2689c5a459db078efcbdcdc1b68'),
        }
    raise FileNotFoundError(f'凭据文件不存在: {token_file}')


# ──────────────────────────────────────────────
# FBI ChatBI API 封装
# ──────────────────────────────────────────────
HDR = {"Content-Type": "application/x-www-form-urlencoded"}


def _post(url, data):
    resp = requests.post(url, headers=HDR, data=data, proxies=PROXIES, timeout=30)
    resp.raise_for_status()
    return resp.json()


def create_session(creds: dict) -> str:
    app_param = json.dumps({"appName": creds['app_name'], "appSecret": creds['app_secret']})
    r = _post(f"{FBI_SERVER}/ai/FbiOpenChatBiAction/createSession", {
        "createSessionParam": json.dumps({
            "assistantId": creds['assistant_id'],
            "name": "汇率自动更新",
            "empId": creds['emp_id'],
            "needCheckPermission": "false",
        }),
        "appParam": app_param,
    })
    if r.get("returnCode") != 0:
        raise RuntimeError(f"创建会话失败: {r.get('returnMessage')}")
    return r["returnValue"]


def get_analysis_agent(creds: dict) -> str:
    app_param = json.dumps({"appName": creds['app_name'], "appSecret": creds['app_secret']})
    r = _post(f"{FBI_SERVER}/ai/FbiOpenChatBiAction/queryAssistantAgent", {
        "assistantId": creds['assistant_id'],
        "appParam": app_param,
    })
    agents = r.get("returnValue", [])
    for priority in ("analysis", "askData"):
        hit = next((a["agentId"] for a in agents if a.get("agentId", "").startswith(priority)), None)
        if hit:
            return hit
    raise RuntimeError("未找到可用的 agent")


def submit_query(creds: dict, session_id: str, agent_id: str, question: str) -> str:
    app_param = json.dumps({"appName": creds['app_name'], "appSecret": creds['app_secret']})
    r = _post(f"{FBI_SERVER}/ai/FbiOpenChatBiAction/createChat", {
        "createChatParam": json.dumps({
            "sessionId": session_id,
            "customAgentId": agent_id,
            "question": question,
            "empId": creds['emp_id'],
            "parentMessageId": "",
            "deepThinkMode": "true",
            "notUseWebSearchTool": "true",
            "notUseClarifyTool": "true",
        }),
        "appParam": app_param,
    })
    if r.get("returnCode") != 0:
        raise RuntimeError(f"提交问题失败: {r.get('returnMessage')}")
    return r["returnValue"]["answerMessageId"]


def poll_result(creds: dict, answer_msg_id: str) -> str:
    app_param = json.dumps({"appName": creds['app_name'], "appSecret": creds['app_secret']})
    start = time.time()
    prev_think_len = 0
    while time.time() - start < MAX_POLL_SEC:
        time.sleep(POLL_INTERVAL)
        r = _post(f"{FBI_SERVER}/ai/FbiOpenChatBiAction/queryUpdateChat", {
            "queryUpdateChatParam": json.dumps({
                "updateMessageId": answer_msg_id,
                "empId": creds['emp_id'],
            }),
            "appParam": app_param,
        })
        if r.get("returnCode") != 0:
            continue
        rv = r.get("returnValue", {})
        think = rv.get("think", "")
        if think:
            prev_think_len = len(think)  # 静默追踪进度，不打印
        final_answer = rv.get("finalAnswer", "")
        # finalize 字段为真, 或 finalAnswer 已有实质内容, 均视为完成
        if rv.get("finalize") or (final_answer and len(final_answer.strip()) > 20):
            return final_answer
    raise TimeoutError(f"等待超过 {MAX_POLL_SEC} 秒，未获取到结果")


# ──────────────────────────────────────────────
# 解析 finalAnswer 中的月度汇率表格
# ──────────────────────────────────────────────
def parse_rates_from_answer(final_answer: str) -> dict:
    """
    从 ChatBI finalAnswer 文本中解析形如 | 2025-04 | 7.302 | 的 Markdown 表格。
    返回 {(year, month): float} 字典。
    """
    rates = {}
    for line in final_answer.splitlines():
        parts = [p.strip().strip('*') for p in line.split('|') if p.strip()]
        if len(parts) < 2:
            continue
        month_str, rate_str = parts[0], parts[1]
        # 月份格式：2025-04 / 2025年4月 等
        for fmt in ('%Y-%m', '%Y年%m月'):
            try:
                dt = datetime.strptime(month_str.strip(), fmt)
                rate = float(rate_str.replace(',', ''))
                rates[(dt.year, dt.month)] = rate
                break
            except (ValueError, TypeError):
                continue
    return rates


# ──────────────────────────────────────────────
# 更新 Excel
# ──────────────────────────────────────────────
def update_excel(rates: dict) -> list:
    """
    把 rates 写入 Excel：
    - 公式（=Bxx）或空白：直接写入
    - 已有数值 + 不是当前月：跳过（保留原始精度）
    - 已有数值 + 是当前月：用最新均值覆盖（月内数据会随时间变化）
    返回变更日志列表。
    """
    from datetime import date
    today = date.today()
    current_month_key = (today.year, today.month)

    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb[SHEET_NAME]
    changes = []

    for row in ws.iter_rows(min_row=2, values_only=False):
        cell_month, cell_rate = row[0], row[1]
        m = cell_month.value
        if not m or not hasattr(m, 'year'):
            continue
        key = (m.year, m.month)
        if key not in rates:
            continue
        v = cell_rate.value
        new_val = rates[key]

        if isinstance(v, str) and v.startswith('='):
            cell_rate.value = new_val
            changes.append(f"  {m.strftime('%Y-%m')}: {v} → {new_val}")
        elif v is None:
            cell_rate.value = new_val
            changes.append(f"  {m.strftime('%Y-%m')}: (空) → {new_val}")
        elif key == current_month_key:
            # 当前月：用最新均值更新
            cell_rate.value = new_val
            changes.append(f"  {m.strftime('%Y-%m')}: {v} → {new_val} (当前月刷新)")
        # 历史月已有数值：跳过

    wb.save(EXCEL_PATH)
    return changes


# ──────────────────────────────────────────────
# 主流程
# ──────────────────────────────────────────────
def main():
    creds = load_credentials()
    session_id = create_session(creds)
    agent_id = get_analysis_agent(creds)

    from datetime import date
    today = date.today()
    start_year = today.year - 2
    question = (
        f"请使用source_id为{SOURCE_ID}的数据集，"
        f"查询{start_year}年4月1日到{today.year}年{today.month}月{today.day}日"
        f"每个月的美元兑人民币汇率均值，按月份列出"
    )
    answer_msg_id = submit_query(creds, session_id, agent_id, question)

    print("⏳ 正在获取汇率...")
    final_answer = poll_result(creds, answer_msg_id)

    rates = parse_rates_from_answer(final_answer)
    if not rates:
        print("⚠️  未能解析汇率数据")
        return

    changes = update_excel(rates)
    if changes:
        print("✅ 已更新:")
        for c in changes:
            print(c)
    else:
        print("✅ 无需更新（所有月份均已有实际数值）")


if __name__ == "__main__":
    main()
