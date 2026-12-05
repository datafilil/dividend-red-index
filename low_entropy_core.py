# -*- coding: utf-8 -*-
"""低熵投资系统核心模块：三态状态机、历史镇定剂、ERP 10Y国债获取、边沿触发通知。"""
import datetime
import json
import os
import re
import smtplib
import urllib.request
from email.mime.text import MIMEText

STATE_META = {
    "TRIGGER": {
        "emoji": "🔴",
        "label": "TRIGGER（重力套利触发）",
        "short": "TRIGGER",
        "bg": "#fef2f2",
        "border": "#ef4444",
        "text": "#991b1b",
        "badge_bg": "#dc2626",
    },
    "WATCH": {
        "emoji": "🟡",
        "label": "WATCH（左侧观察区）",
        "short": "WATCH",
        "bg": "#fffbeb",
        "border": "#f59e0b",
        "text": "#92400e",
        "badge_bg": "#d97706",
    },
    "COAST": {
        "emoji": "🟢",
        "label": "COAST（静默滑行）",
        "short": "COAST",
        "bg": "#ecfdf5",
        "border": "#10b981",
        "text": "#065f46",
        "badge_bg": "#059669",
    },
}


def consec_below_days(closes, ma_series, idx=None):
    """计算截至 idx（默认最后一日）连续收盘 < MA 的交易日天数。"""
    if idx is None:
        idx = len(closes) - 1
    cnt = 0
    while idx >= 0:
        m = ma_series[idx]
        if m is None or closes[idx] >= m:
            break
        cnt += 1
        idx -= 1
    return cnt


def compute_state_machine(close, ma250, ma500, diff_40, consec_below_ma500):
    """严格按优先级自上而下判定三态状态机。

    Returns:
        dict with keys: state, emoji, label, reason, action, meta
    """
    ma500_dev = (close - ma500) / ma500 if (ma500 is not None and ma500 != 0) else 0.0
    ma250_dev = (close - ma250) / ma250 if (ma250 is not None and ma250 != 0) else 0.0

    # 1. TRIGGER（重力套利触发）
    if consec_below_ma500 >= 3 and ma500_dev < -0.02 and diff_40 < 0:
        state = "TRIGGER"
        reason = (
            f"连续破 MA500 {consec_below_ma500} 天（≥3天）、"
            f"MA500 偏离 {ma500_dev*100:+.2f}%（<-2.0%）且 40 日收益差 {diff_40*100:+.2f}%（<0%）。"
        )
        action = "左侧极低频加码窗口打开。按既定分批纪律动用固收底仓；下方已自动展开历史破位修复参照。"
    # 2. WATCH（左侧观察区）
    elif (ma250 is not None and close < ma250) and diff_40 <= 0:
        state = "WATCH"
        reason = (
            f"收盘低于 MA250（偏离 {ma250_dev*100:+.2f}%）且 40 日收益差 {diff_40*100:+.2f}%（≤0%），"
            f"尚未满足 TRIGGER 条件（MA500 偏离 {ma500_dev*100:+.2f}%，连破 {consec_below_ma500} 天）。"
        )
        action = "估值溢价开始挤出、拥挤度已回落至零轴以下。进入观察名单，常态定投照旧，暂不动用大额底仓。"
    # 3. COAST（静默滑行）
    else:
        state = "COAST"
        crowd_desc = "仍处拥挤区" if diff_40 > 0 else "未触发左侧破位"
        reason = f"MA500 偏离 {ma500_dev*100:+.2f}% 且 40 日收益差 {diff_40*100:+.2f}% {crowd_desc}。"
        action = "无左侧重力套利机会。常态定投照旧，固收底仓不动，可关闭页面。"

    return {
        "state": state,
        "emoji": STATE_META[state]["emoji"],
        "label": STATE_META[state]["label"],
        "reason": reason,
        "action": action,
        "ma500_dev": ma500_dev,
        "ma250_dev": ma250_dev,
        "meta": STATE_META[state],
    }


def _max_drawdown(prices):
    """计算区间最大回撤（负数百分比，如 -12.34）。"""
    if not prices or len(prices) < 2:
        return 0.0
    peak = prices[0]
    mdd = 0.0
    for p in prices:
        if p > peak:
            peak = p
        dd = (p / peak - 1.0) * 100.0
        if dd < mdd:
            mdd = dd
    return mdd


def compute_tranquilizer_rows(episodes, p_dates, p_close, ma500):
    """为历史破 MA500 区间计算最深日之后 1年/3年 全收益涨跌幅与期间最大回撤。"""
    rows = []
    for ep in episodes:
        # ep: list of (idx, date, close)
        deep_item = min(ep, key=lambda x: x[2] / ma500[x[0]] - 1.0)
        deep_idx, deep_date, deep_close = deep_item
        deep_dev = (deep_close / ma500[deep_idx] - 1.0) * 100.0

        def _horizon(days):
            end_idx = deep_idx + days
            if end_idx >= len(p_close):
                return "进行中", "进行中"
            ret = (p_close[end_idx] / deep_close - 1.0) * 100.0
            mdd = _max_drawdown(p_close[deep_idx : end_idx + 1])
            return f"{ret:+.2f}%", f"{mdd:.2f}%"

        ret1y, mdd1y = _horizon(250)
        ret3y, mdd3y = _horizon(750)
        rows.append({
            "start": ep[0][1],
            "end": ep[-1][1],
            "n": len(ep),
            "deep_date": deep_date,
            "deep_dev": deep_dev,
            "ret1y": ret1y,
            "mdd1y": mdd1y,
            "ret3y": ret3y,
            "mdd3y": mdd3y,
        })
    rows.sort(key=lambda r: r["n"], reverse=True)
    return rows


def fetch_cgb10y_latest(erp_html_path=None):
    """获取最新 10 年期国债收益率（%）。优先东财接口，失败则回退读取 analysis/erp.html。"""
    url = (
        "https://datacenter-web.eastmoney.com/api/data/v1/get?"
        "reportName=RPTA_WEB_TREASURY_YIELD&columns=SOLAR_DATE,EMM00166466"
        "&pageNumber=1&pageSize=1&sortColumns=SOLAR_DATE&sortTypes=-1"
    )
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=5) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            rows = (data.get("result") or {}).get("data") or []
            if rows and rows[0].get("EMM00166466") is not None:
                return float(rows[0]["EMM00166466"]), str(rows[0].get("SOLAR_DATE", ""))[:10]
    except Exception:
        pass

    if erp_html_path and os.path.exists(erp_html_path):
        try:
            txt = open(erp_html_path, encoding="utf-8").read()
            m = re.search(r"const\s+D\s*=\s*(\{.*?\});", txt, re.S)
            if m:
                d = json.loads(m.group(1))
                cgb = d.get("cgb10y") or []
                dates = d.get("dates") or []
                if cgb:
                    return float(cgb[-1]), (dates[-1] if dates else "")
        except Exception:
            pass
    return None, ""


def load_last_state(path):
    """读取持久化状态 JSON。"""
    if not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def save_last_state(path, date_str, state):
    """保存当前状态到持久化 JSON。"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    payload = {
        "date": str(date_str),
        "state": state,
        "updated_at": datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds"),
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def should_notify(prev_state, curr_state, force_notify=False):
    """边沿触发判定：仅当状态跃迁或显式 force_notify 时返回 True。"""
    if force_notify:
        return True
    if prev_state is None:
        return False
    return prev_state != curr_state


def build_notification(prev_state, sm_result, date_str, consec_days, diff_40, erp_val, site_url="https://dividend-index-reminder.datat.workers.dev/"):
    """构造极简通知标题与正文。"""
    curr_state = sm_result["state"]
    prev_emoji = STATE_META.get(prev_state, {}).get("emoji", "⚪") if prev_state else "⚪"
    curr_emoji = sm_result["emoji"]
    title = f"[红利低频提醒] 状态跃迁：{prev_emoji}→{curr_emoji} {sm_result['label']} ({date_str})"
    erp_str = f"{erp_val:+.2f}%" if erp_val is not None else "—"
    body = (
        f"状态跃迁：{prev_state or 'NONE'} → {curr_state} ({date_str})\n"
        f"1. MA500 偏离：{sm_result['ma500_dev']*100:+.2f}%（连破 {consec_days} 天）\n"
        f"2. 40日收益差：{diff_40*100:+.2f}%\n"
        f"3. 股债利差 ERP：{erp_str}\n\n"
        f"行动指令：{sm_result['action']}\n"
        f"直达看板：{site_url}"
    )
    return title, body


def send_edge_notification(title, body):
    """发送通知（支持 NOTIFY_WEBHOOK_URL 与 SMTP 环境变量），未配置时仅打印日志。"""
    sent = False
    webhook = os.environ.get("NOTIFY_WEBHOOK_URL", "").strip()
    if webhook:
        try:
            payload = json.dumps({"title": title, "text": body, "content": body}).encode("utf-8")
            req = urllib.request.Request(
                webhook,
                data=payload,
                headers={"Content-Type": "application/json; charset=utf-8"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=10) as resp:
                print(f"[通知] Webhook 推送成功 (HTTP {resp.status})")
                sent = True
        except Exception as e:
            print(f"[通知] Webhook 推送失败: {e}")

    smtp_host = os.environ.get("SMTP_HOST", "").strip()
    smtp_user = os.environ.get("SMTP_USER", "").strip()
    smtp_pass = os.environ.get("SMTP_PASS", "").strip()
    email_to = os.environ.get("NOTIFY_EMAIL_TO", "").strip()
    if smtp_host and smtp_user and smtp_pass and email_to:
        try:
            port = int(os.environ.get("SMTP_PORT", "465"))
            msg = MIMEText(body, "plain", "utf-8")
            msg["Subject"] = title
            msg["From"] = smtp_user
            msg["To"] = email_to
            with smtplib.SMTP_SSL(smtp_host, port, timeout=10) as server:
                server.login(smtp_user, smtp_pass)
                server.sendmail(smtp_user, [x.strip() for x in email_to.split(",") if x.strip()], msg.as_string())
            print(f"[通知] SMTP 邮件推送成功 -> {email_to}")
            sent = True
        except Exception as e:
            print(f"[通知] SMTP 邮件推送失败: {e}")

    if not sent:
        print(f"[通知] 未配置推送通道（NOTIFY_WEBHOOK_URL / SMTP_*），跳过实际发送。\n--- 通知预览 ---\n{title}\n{body}\n----------------")
    return sent
