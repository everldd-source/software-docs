"""Language variations must not turn predictions into measured evidence."""

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "software-docs/scripts"))
from semantics import audit_prose


class Prose(unittest.TestCase):
    def audit(self, policy, *texts):
        docs = {str(i): [("3.2", i, text)] for i, text in enumerate(texts)}
        return audit_prose(
            [dict(id="R", source="task", **policy)], docs, {"TC/1": "VOID"}
        )

    def test_alias_version_and_silent_disagreement(self):
        rule = {
            "kind": "code",
            "terms": ["未命中", "查无此盒", "找不到盒号"],
            "step": "TC/1",
            "required": ["0", "1"],
        }
        found, errors, pending = self.audit(
            rule,
            "旧版未命中返回 MISS。",
            "查无此盒时提示 VOID。",
            "查询未命中返回 MISS。",
        )
        self.assertEqual(len(errors), 2)
        self.assertIn("2/3.2", errors[0])
        self.assertEqual(found["R"]["documents"], ["1"])
        self.assertFalse(pending)

    def test_negation_and_ambiguity(self):
        rule = {"kind": "code", "terms": ["未命中"], "step": "TC/1"}
        f, e, p = self.audit(
            rule,
            "未命中不得返回 VOID",
            "未命中不再返回 MISS",
            "未命中可能返回 VOID",
            "未命中返回 VOID 或 MISS",
        )
        self.assertEqual((len(e), len(p)), (1, 2))
        self.assertFalse(f["R"]["documents"])

    def test_equivalent_units_and_scope(self):
        rule = {
            "kind": "quantity",
            "terms": ["响应时间"],
            "value": 900,
            "unit": "ms",
            "condition": "低温",
            "other_conditions": ["常温"],
            "mode": "actual",
        }
        f, e, p = self.audit(
            rule,
            "低温实测响应时间0.9秒",
            "低温实测响应时间为900毫秒",
            "常温实测响应时间900毫秒",
            "低温预计响应时间0.9秒",
            "低温实测响应时间0.91秒",
        )
        self.assertEqual(f["R"]["documents"], ["0", "1"])
        self.assertEqual((len(e), len(p)), (1, 2))

    def test_verdict_derived_from_completed_execution(self):
        rule = {"kind": "verdict", "steps": 1, "terms": ["本轮测试"]}
        f, e, p = self.audit(
            rule, "本轮测试全部通过", "本轮测试未全部通过", "本轮测试预计全部通过"
        )
        self.assertEqual(f["R"]["documents"], ["0"])
        self.assertEqual((len(e), len(p)), (1, 1))
        with self.assertRaises(ValueError):
            self.audit(dict(rule, steps=2), "本轮测试全部通过")

    def test_boundary(self):
        rule = {
            "kind": "quantity",
            "terms": ["重量"],
            "value": 5000,
            "unit": "g",
            "op": "<=",
        }
        f, e, p = self.audit(
            rule, "重量不得超过5千克", "重量小于5000克", "重量≤5000 g", "重量5000磅"
        )
        self.assertEqual(f["R"]["documents"], ["0", "2"])
        self.assertEqual((len(e), len(p)), (1, 1))

    def test_mixed_claims_and_signed_quantities(self):
        code = {"kind": "code", "terms": ["未命中"], "step": "TC/1"}
        f, e, p = self.audit(code, "未命中返回 VOID，实际却返回 MISS")
        self.assertEqual((f["R"]["documents"], e, len(p)), ([], [], 1))
        qty = {"kind": "quantity", "terms": ["上限"], "value": 5, "unit": "kg"}
        f, e, p = self.audit(qty, "上限为−5000 g", "上限为5 kg，另有4 kg")
        self.assertEqual((f["R"]["documents"], len(e), len(p)), ([], 1, 1))

    def test_overwrite(self):
        rule = {
            "kind": "action",
            "terms": ["重录"],
            "verbs": ["覆盖原值"],
            "opposites": ["保持原值"],
            "value": False,
        }
        f, e, p = self.audit(
            rule,
            "重录不允许覆盖原值",
            "重录后应保持原值",
            "重录可覆盖原值",
            "重录并非不能覆盖原值",
            "重录不报错，但会覆盖原值",
            "重录后保持原值，又覆盖原值",
        )
        self.assertEqual(f["R"]["documents"], ["0", "1"])
        self.assertEqual((len(e), len(p)), (2, 2))
