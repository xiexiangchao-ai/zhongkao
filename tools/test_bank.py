import sys
import unittest
from argparse import Namespace
from pathlib import Path
from unittest.mock import patch

sys.path.append(str(Path(__file__).resolve().parents[1] / "题库" / "依赖"))

from docx import Document
from PIL import Image

import bank
import papers
import word


class BankTests(unittest.TestCase):
    def test_boundaries(self):
        lines = ["1. 本试卷分三部分", "2. 答题纸", "1．2024年", "（多选）2．题", "3、题"]
        self.assertEqual(papers.boundaries(lines), {"1": 2, "2": 3, "3": 4})
        self.assertEqual(papers.independent_answers(["题号│1.A 2.B", "│3.答案"], {"1", "2", "3"}),
                         {"1": 0, "2": 0, "3": 1})

    def test_math(self):
        xml = word.formula(r"\frac{\sqrt{2}}{3}")
        self.assertIsNotNone(xml.find(".//" + papers.M + "f"))
        self.assertIsNotNone(xml.find(".//" + papers.M + "rad"))

        with self.assertRaises(ValueError):
            word.question(["[[q1]]"], {"原生公式": {}}, {})

    def test_combination(self):
        with bank.staging() as root:
            rows = []

            for i in range(2):
                img = root / f"{i}.png"
                Image.new("RGB", (100, 80), ["red", "green"][i]).save(img)
                doc = Document()
                doc.add_paragraph("问题").add_run().add_picture(str(img))
                doc.save(root / f"{i}.docx")
                rows.append(dict(题目文件=f"{i}.docx", 建议答题空行数=3, 年份=2026, 区县="嘉定区",
                                 模考类型="一模", 来源题号=19, 难度数值=3, 完整答案="$x=3$", 必要证明="", 答案资源路径=""))

            out = word.exam(rows, root, "测试")
            out.save(root / "out.docx")
            result = Document(root / "out.docx")
            self.assertEqual(len(result.inline_shapes), 2)
            self.assertEqual(len([r for r in result.part.rels.values() if r.reltype.endswith("/image")]), 2)
            ps = result.paragraphs
            self.assertEqual(ps[1].text, "1．问题")
            self.assertEqual(ps[5].text, "2．问题")
            self.assertEqual(ps[9].text, "参考答案")

            for i in (2, 3, 4, 6, 7, 8):
                self.assertEqual(ps[i].text, "")
                self.assertEqual(ps[i].paragraph_format.line_spacing, 1.5)
                self.assertEqual(ps[i].paragraph_format.space_after, 0)

    def test_threshold_and_repeat(self):
        with bank.staging() as root:
            data = dict(编号="M2026一模嘉定区", 试题="数学/原卷.docx", 题号={"1": 0, "2": 1}, q=["1. 相同问题", "2. 相同问题"])
            r = dict(题号=1, 难度=2, 难度原因="单步求解")
            rows = []
            self.assertEqual(bank.prepare(r, data, root, rows), "")
            self.assertFalse(rows)
            r.update(难度=3, 题目大类型="圆与扇形", 题目小类型="弧长", 题型="计算题", 题目摘要="求弧长",
                     完整答案="$2\\pi$", 简单提示="提示", 建议答题空行数=5, 建议用时=4, 解题方法="方法", 易错点="易错点",
                     辅助知识点="一次函数")
            uid = bank.prepare(r, data, root, rows)
            self.assertEqual(bank.prepare(dict(r, 题号=2), data, root, rows), uid)
            self.assertEqual(len(rows), 1)
            self.assertIn("嘉定区-2", rows[0]["重复来源"])

            with patch("bank.valid"):
                args = Namespace(subject="数学", topic="圆形和扇形", min_star=3, max_star=5, star=None,
                                 region=None, year=None, kind=None, mode=None, limit=None)
                self.assertEqual(bank.select(rows, args), rows)
                args.topic = "一次函数"
                self.assertFalse(bank.select(rows, args))
                args.topic = "弧长"
                args.min_star = 4
                self.assertFalse(bank.select(rows, args))


if __name__ == "__main__":
    unittest.main()
