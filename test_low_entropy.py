# -*- coding: utf-8 -*-
"""低熵投资系统单元测试：状态机、历史镇定剂、边沿触发通知。"""
import json
import os
import unittest

from low_entropy_core import (
    build_notification,
    compute_state_machine,
    compute_tranquilizer_rows,
    consec_below_days,
    should_notify,
)

HERE = os.path.dirname(os.path.abspath(__file__))


def _load_bars(path):
    with open(path, encoding="utf-8") as f:
        raw = json.load(f)
    return sorted(raw, key=lambda x: x["date"])


def _sma(closes, w):
    out = [None] * len(closes)
    s = 0.0
    for i, c in enumerate(closes):
        s += c
        if i >= w:
            s -= closes[i - w]
        if i >= w - 1:
            out[i] = s / w
    return out


class TestLowEntropySystem(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        p_bars = _load_bars(os.path.join(HERE, "cache", "h00922.json"))
        b_bars = _load_bars(os.path.join(HERE, "cache", "H00985.json"))
        b_map = {x["date"]: x["close"] for x in b_bars}
        common = [x for x in p_bars if x["date"] in b_map]
        cls.dates = [x["date"] for x in common]
        cls.closes = [float(x["close"]) for x in common]
        cls.b_closes = [float(b_map[x["date"]]) for x in common]
        cls.ma250 = _sma(cls.closes, 250)
        cls.ma500 = _sma(cls.closes, 500)
        cls.diff40 = {}
        for i in range(40, len(cls.dates)):
            r_p = cls.closes[i] / cls.closes[i - 40] - 1.0
            r_b = cls.b_closes[i] / cls.b_closes[i - 40] - 1.0
            cls.diff40[cls.dates[i]] = r_p - r_b

    def test_2026_12_04_coast(self):
        if "2026-12-04" not in self.dates:
            self.skipTest("2026-12-04 not in cache/h00922.json")
        idx = self.dates.index("2026-12-04")
        c = consec_below_days(self.closes, self.ma500, idx)
        res = compute_state_machine(
            self.closes[idx], self.ma250[idx], self.ma500[idx], self.diff40["2026-12-04"], c
        )
        self.assertEqual(res["state"], "COAST")

    def test_2026_06_30_trigger_and_tranquilizer(self):
        if "2026-06-30" not in self.dates:
            self.skipTest("2026-06-30 not in cache/h00922.json")
        idx = self.dates.index("2026-06-30")
        c = consec_below_days(self.closes, self.ma500, idx)
        res = compute_state_machine(
            self.closes[idx], self.ma250[idx], self.ma500[idx], self.diff40["2026-06-30"], c
        )
        self.assertEqual(res["state"], "TRIGGER")

        # 构造一个历史破位区间测试镇定剂
        ep = [(i, self.dates[i], self.closes[i]) for i in range(idx - 5, idx + 1)]
        rows = compute_tranquilizer_rows([ep], self.dates, self.closes, self.ma500)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["ret3y"], "进行中")

    def test_watch_state(self):
        res = compute_state_machine(close=98.0, ma250=100.0, ma500=100.0, diff_40=-0.01, consec_below_ma500=1)
        self.assertEqual(res["state"], "WATCH")

    def test_edge_triggered_notification(self):
        self.assertFalse(should_notify("COAST", "COAST", force_notify=False))
        self.assertFalse(should_notify(None, "COAST", force_notify=False))
        self.assertTrue(should_notify("COAST", "WATCH", force_notify=False))
        self.assertTrue(should_notify("WATCH", "TRIGGER", force_notify=False))
        self.assertTrue(should_notify("COAST", "COAST", force_notify=True))

        sm = compute_state_machine(close=95.0, ma250=100.0, ma500=100.0, diff_40=-0.05, consec_below_ma500=4)
        title, body = build_notification("WATCH", sm, "2026-06-30", 4, -0.05, 2.96)
        self.assertIn("🟡→🔴", title)
        self.assertIn("TRIGGER", title)
        self.assertIn("https://dividend-index-reminder.datat.workers.dev/", body)


if __name__ == "__main__":
    unittest.main(verbosity=2)
