import base64
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
PNG = ("iVBORw0KGgoAAAANSUhEUgAAABgAAAAQCAIAAACDRijCAAAAHElEQVR4"
       "nGP8//8/AzUAE1VMGTVo1KBRg0awQQDqqQMdY/ZygwAAAABJRU5ErkJggg==")


def thesis():
    paragraph = "系统按业务规则处理申请并记录状态变化。"
    return {
        "cover": {
            "year": 2028, "month": 5, "title_cn": "实验室预约系统设计与实现",
            "title_en": "Design and Implementation of a Lab Booking System",
            "student": "测试学生", "student_id": "001234", "college": "计算机学院",
            "class_name": "软件一班", "major": "软件工程", "degree": "工学学士",
            "advisor": "测试教师", "advisor_title": "讲师",
        },
        "declaration": {"signature": "figure.png", "date": "2028-05-02"},
        "abstract_cn": {"paragraphs": [paragraph * 30], "keywords": ["预约", "实验室", "软件工程"]},
        "abstract_en": {"paragraphs": ["The system records laboratory reservations and their status."],
                        "keywords": ["booking", "laboratory", "software engineering"]},
        "chapters": [
            {"title": "绪论", "blocks": [
                {"type": "paragraph", "text": "已有研究见[1-10]，系统结构如图 1.1 所示，角色如表 1.1 所示。"},
                {"type": "heading", "level": 2, "text": "概要"},
                {"type": "heading", "level": 3, "text": "系统角色"},
                {"type": "figure", "path": "figure.png", "caption": "系统结构图"},
                {"type": "table", "caption": "系统角色表", "headers": ["角色", "职责"],
                 "rows": [["管理员", "审核预约"], ["学生", "提交预约"]]},
                {"type": "equation", "text": "t = a + b"},
            ] + [{"type": "paragraph", "text": paragraph * 20} for _ in range(30)]},
            {"title": "结论", "blocks": [{"type": "paragraph", "text": paragraph}]},
        ],
        "references": [f"测试作者. 自动化测试条目{i}[M]. 测试出版社, 2026." for i in range(8)]
                      + ["Example A. Test entry one[M]. Test Press, 2026.",
                         "Example B. Test entry two[M]. Test Press, 2026."],
        "acknowledgments": ["感谢指导教师。"],
        "appendices": [{"title": "代码清单", "blocks": [
            {"type": "heading", "level": 2, "text": "测试代码"},
            {"type": "code", "text": "def booking():\n    return True"},
        ]}],
    }


class GenerateDocxTest(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        self.path = Path(self.folder.name)
        (self.path / "figure.png").write_bytes(base64.b64decode(PNG))
        self.manifest = self.path / "thesis.json"
        self.output = self.path / "result.docx"

    def run_generator(self, data):
        self.manifest.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        return subprocess.run(
            [sys.executable, str(SCRIPTS / "generate_docx.py"), str(self.manifest), str(self.output)],
            cwd=ROOT, capture_output=True, text=True,
        )

    def test_generates_template_based_document_and_checker_understands_toc(self):
        result = self.run_generator(thesis())
        self.assertEqual(result.returncode, 0, result.stderr)
        doc = Document(self.output)
        texts = [p.text for p in doc.paragraphs]
        self.assertEqual(len(doc.sections), 9)
        self.assertEqual(doc.tables[0].cell(0, 0).paragraphs[0].text, "实验室预约系统设计与实现")
        self.assertIn("001234", "\n".join(cell.text for row in doc.tables[2].rows for cell in row.cells))
        cover = doc.sections[0].first_page_header._element
        self.assertIn("2028届", "".join(cover.xpath(".//w:t/text()")))
        self.assertTrue(cover.xpath(".//w:drawing"))
        self.assertEqual(len(doc.inline_shapes), 2)
        self.assertIn("2028 年 5 月 2 日", texts)
        self.assertLess(texts.index("原创性声明"), texts.index("设计总说明"))
        self.assertIn("1.1.1 系统角色", texts)
        self.assertIn("A.1 测试代码", texts)
        self.assertIn("    return True", texts)
        self.assertIn("图 1.1 系统结构图", texts)
        self.assertIn("表 1.1 系统角色表", texts)
        self.assertIn("（1.1）", "\n".join(texts))
        self.assertTrue(doc.tables[3]._tbl.xpath(".//w:tblHeader"))
        self.assertTrue(any(r.font.superscript for p in doc.paragraphs for r in p.runs if r.text == "[1-10]"))
        self.assertTrue(any('TOC \\o "1-3"' in s for s in doc.element.xpath(".//w:instrText/text()")))
        for i in (0, 1, 4):
            self.assertNotIn("PAGE", doc.sections[i].even_page_footer._element.xml)
            self.assertNotIn("PAGE", doc.sections[i].footer._element.xml)
        for i in (2, 3, 5, 6, 7, 8):
            self.assertIn("PAGE", doc.sections[i].even_page_footer._element.xml)
        for i, fmt, start in [(2, "upperRoman", "1"), (3, "upperRoman", None),
                              (5, "decimal", "1"), (6, "decimal", None)]:
            number = doc.sections[i]._sectPr.find(qn("w:pgNumType"))
            self.assertEqual((number.get(qn("w:fmt")), number.get(qn("w:start"))), (fmt, start))

        report = self.path / "checks.json"
        check = subprocess.run(
            [sys.executable, str(SCRIPTS / "check_format.py"), str(self.output),
             "--json", str(report), "--year", "2028"],
            cwd=ROOT, capture_output=True, text=True,
        )
        self.assertEqual(check.returncode, 0, check.stdout + check.stderr)
        checks = json.loads(report.read_text(encoding="utf-8"))
        findings = checks["findings"]
        self.assertGreaterEqual(checks["stats"]["正文主体字数"], 10000)
        self.assertEqual(checks["stats"]["公式数量"], 1)
        self.assertTrue(any(f["code"] == "ST-27" and "更新" in f["problem"] for f in findings))
        self.assertFalse([f for f in findings if f["level"] == "WARNING" and f["code"] != "ST-27"], findings)

    def test_invalid_blocks_do_not_create_a_document(self):
        data = thesis()
        data["chapters"][0]["blocks"][4]["rows"] = [["缺少一个单元格"]]
        result = self.run_generator(data)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("chapters[0].blocks[4].rows[0]", result.stderr)
        self.assertFalse(self.output.exists())

    def test_missing_image_does_not_overwrite_and_optional_parts_can_be_omitted(self):
        data = thesis()
        data.pop("declaration")
        data.pop("appendices")
        self.assertEqual(self.run_generator(data).returncode, 0)
        doc = Document(self.output)
        self.assertEqual(len(doc.sections), 8)
        self.assertIn("本人签名：", "".join(p.text for p in doc.paragraphs))
        previous = self.output.read_bytes()
        data["chapters"][0]["blocks"][3]["path"] = "missing.png"
        result = self.run_generator(data)
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(self.output.read_bytes(), previous)
        self.output.unlink()
        result = self.run_generator(data)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("missing.png", result.stderr)
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
