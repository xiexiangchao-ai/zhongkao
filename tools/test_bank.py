import sys
import unittest
from argparse import Namespace
from pathlib import Path
from unittest.mock import patch

sys.path.append(str(Path(__file__).resolve().parents[1] / "题库" / "依赖"))

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm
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

        vector = word.formula(r"\overrightarrow{AB}=\vec a")
        self.assertEqual(len(vector.findall(".//" + papers.M + "groupChrPr")), 2)

        with self.assertRaises(ValueError):
            word.question(["[[q1]]"], {"原生公式": {}}, {})

    def test_group_keeps_image_and_pointer(self):
        with bank.staging() as root:
            image = root / "meter.png"
            Image.new("RGB", (120, 60), "white").save(image)
            document = Document()
            drawing = document.add_picture(str(image))._inline
            graphic = drawing.find(".//" + qn("a:graphicData"))
            namespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
            group = parse_xml(f'<wpg:wgp xmlns:wpg="{namespace}"><wpg:cNvGrpSpPr/></wpg:wgp>')
            graphic.set("uri", namespace)
            group.append(graphic[0])
            graphic.append(group)
            rid = group.find(".//" + qn("a:blip")).get(papers.REL + "embed")
            filename = root / "source.docx"
            document.save(filename)
            data = {"试题": str(filename), "原生公式": {}, "图片": {"q" + rid[3:]: "word/media/image1.png"}}

            with patch.object(word, "source", return_value=filename), patch.object(papers, "source", return_value=filename):
                doc = word.question(["读数", "[[g1]]"], data, {"g1": "组合图"})

            doc.save(root / "question.docx")
            result = word.document()
            word.merge(result, root / "question.docx", 1, 1, 0)
            copied = result.element.find(".//{" + namespace + "}wgp")
            self.assertIsNotNone(copied)
            self.assertIsNotNone(copied.find("{" + namespace + "}cNvGrpSpPr"))
            ref = copied.find(".//" + qn("a:blip")).get(papers.REL + "embed")
            self.assertEqual(result.part.related_parts[ref].blob, image.read_bytes())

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

    def test_exam_figure_sizes(self):
        with bank.staging() as root:
            image = root / "diagram.png"
            Image.new("RGB", (160, 100), "white").save(image)
            source = Document()
            source.add_paragraph("如图")

            for width in (12, 2):
                source.add_picture(str(image), width=Cm(width))

            source.add_picture(str(image), width=Cm(15), height=Cm(6))
            file = root / "question.docx"
            source.save(file)
            original = file.read_bytes()
            doc = word.document()
            word.merge(doc, file, 1, 1, 0, "数学")
            self.assertEqual(file.read_bytes(), original)
            self.assertEqual(len(doc.inline_shapes), 3)

            for shape, expected in zip(doc.inline_shapes, [(7, 4.375), (2, 1.25), (10.5, 4.2)]):
                self.assertAlmostEqual(shape.width.cm, expected[0], places=4)
                self.assertAlmostEqual(shape.height.cm, expected[1], places=4)
                outer = shape._inline.find(".//" + qn("a:ext"))
                self.assertEqual(int(outer.get("cx")), shape.width)
                self.assertEqual(int(outer.get("cy")), shape.height)

    def test_figure_context_and_layout(self):
        with bank.staging() as root:
            image = root / "diagram.png"
            Image.new("RGB", (200, 100), "white").save(image)
            doc = word.document()
            limits = word.figure_limits("物理", "根据刻度读数")
            doc.add_picture(str(image), width=Cm(14))
            pair = doc.add_paragraph()

            for _ in range(2):
                pair.add_run().add_picture(str(image), width=Cm(12))

            table = doc.add_table(rows=1, cols=2)
            cell = table.cell(0, 0)
            cell.width = Cm(5)
            cell.paragraphs[0].add_run().add_picture(str(image), width=Cm(10))
            word.fit_figures(doc.element.body, limits, word.content_width(doc))
            single, left, right, inside = doc.inline_shapes
            self.assertAlmostEqual(single.height.cm, 6.2)
            self.assertLess(left.width + right.width, word.content_width(doc))
            self.assertEqual(left.width, right.width)
            self.assertLess(inside.width, cell.width)
            self.assertLessEqual(abs(inside.width - 2 * inside.height), 1)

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
