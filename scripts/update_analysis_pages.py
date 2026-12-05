# -*- coding: utf-8 -*-
"""定时更新 analysis/ 下的延伸研究子页（配合 weekly-report.yml 每日/每周运行）。"""
import datetime
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from low_entropy_core import fetch_cgb10y_latest
ANALYSIS_DIR = os.path.join(HERE, "analysis")
CACHE_H00922 = os.path.join(HERE, "cache", "h00922.json")


def _latest_h00922_date():
    if not os.path.exists(CACHE_H00922):
        return None
    try:
        bars = json.load(open(CACHE_H00922, encoding="utf-8"))
        if bars:
            return max(b["date"] for b in bars)
    except Exception:
        pass
    return None


def update_erp_html(last_date):
    path = os.path.join(ANALYSIS_DIR, "erp.html")
    if not os.path.exists(path):
        return False
    txt = open(path, encoding="utf-8").read()
    cgb_val, cgb_date = fetch_cgb10y_latest(path)
    target_date = cgb_date or last_date
    if not target_date:
        return False
    new_txt = re.sub(r"数据截至\s*<b>[0-9-]+</b>", f"数据截至 <b>{target_date}</b>", txt)
    if cgb_val is not None:
        new_txt = re.sub(
            r'(<div class="t">10年期国债</div><div class="v">)[0-9.]+(<span class="u">%</span></div>)',
            rf"\g<1>{cgb_val:.2f}\g<2>",
            new_txt,
        )
    if new_txt != txt:
        open(path, "w", encoding="utf-8").write(new_txt)
        print(f"[analysis] 已更新 erp.html (截至 {target_date})")
        return True
    return False


def update_index_html(last_date):
    path = os.path.join(ANALYSIS_DIR, "index.html")
    if not os.path.exists(path):
        return False
    txt = open(path, encoding="utf-8").read()
    new_txt = txt
    # 确保包含新迁出的 trend.html 与 constituents.html 入口
    if "constituents.html" not in new_txt and "./sharpe.html" in new_txt:
        extra = (
            '\n<a class="card" href="./constituents.html">\n'
            '  <div class="t">样本档案：100只成分股与定期调整</div>\n'
            '  <div class="d">前十大权重、股息率、每年12月单因子新陈代谢与剔除候选预警</div>\n'
            '</a>\n'
            '<a class="card" href="./trend.html">\n'
            '  <div class="t">长期趋势（对数-对数 · 二阶拟合）</div>\n'
            '  <div class="d">2016年起 log-log 二阶拟合与 ±1.5σ(MAD) 置信带</div>\n'
            '</a>'
        )
        new_txt = new_txt.replace('</a>\n</div>', f'</a>{extra}\n</div>', 1)
    if new_txt != txt:
        open(path, "w", encoding="utf-8").write(new_txt)
        print("[analysis] 已更新 analysis/index.html")
        return True
    return False


def update_ma_days_html(last_date):
    path = os.path.join(ANALYSIS_DIR, "ma-days.html")
    if not os.path.exists(path) or not last_date:
        return False
    txt = open(path, encoding="utf-8").read()
    new_txt = re.sub(r"数据截至\s*<b>[0-9-]+</b>", f"数据截至 <b>{last_date}</b>", txt)
    if new_txt != txt:
        open(path, "w", encoding="utf-8").write(new_txt)
        print(f"[analysis] 已更新 ma-days.html (截至 {last_date})")
        return True
    return False


def fetch_etf_515180_nav():
    """从天天基金/东财公开接口获取 515180 最新单位净值、累计净值与净值日期。"""
    import urllib.request
    url = "https://api.fund.eastmoney.com/f10/lsjz?fundCode=515180&pageIndex=1&pageSize=1"
    try:
        req = urllib.request.Request(
            url,
            headers={
                "User-Agent": "Mozilla/5.0",
                "Referer": "https://fundf10.eastmoney.com/",
            },
        )
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            rows = ((data.get("Data") or {}).get("LSJZList")) or []
            if rows:
                r = rows[0]
                return {
                    "date": str(r.get("FSRQ", ""))[:10],
                    "nav": float(r["DWJZ"]),
                    "acc_nav": float(r["LJJZ"]) if r.get("LJJZ") else None,
                }
    except Exception:
        pass
    return None


def update_etf_515180_html():
    path = os.path.join(ANALYSIS_DIR, "etf-515180.html")
    if not os.path.exists(path):
        return False
    info = fetch_etf_515180_nav()
    if not info:
        return False
    txt = open(path, encoding="utf-8").read()
    new_txt = re.sub(r"净值\s*<b>[0-9-]+</b>", f"净值 <b>{info['date']}</b>", txt)
    new_txt = re.sub(
        r'(<div class="t">单位净值</div><div class="v">)[0-9.]+(<i>元</i></div>)',
        rf"\g<1>{info['nav']:.4f}\g<2>",
        new_txt,
    )
    if new_txt != txt:
        open(path, "w", encoding="utf-8").write(new_txt)
        print(f"[analysis] 已更新 etf-515180.html (净值 {info['nav']:.4f}, {info['date']})")
        return True
    return False


def main():
    last_date = _latest_h00922_date() or datetime.date.today().isoformat()
    update_erp_html(last_date)
    update_ma_days_html(last_date)
    update_etf_515180_html()
    update_index_html(last_date)


if __name__ == "__main__":
    main()
