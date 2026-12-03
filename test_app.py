import io
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from app import app, TOKEN


def pdf(text):
    stream = f"BT /F1 12 Tf 30 700 Td ({text}) Tj ET".encode()
    objects = [b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
               b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
               b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream"]
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for n, obj in enumerate(objects, 1):
        offsets.append(len(out))
        out.extend(f"{n} 0 obj\n".encode() + obj + b"\nendobj\n")
    start = len(out)
    out.extend(b"xref\n0 6\n0000000000 65535 f \n")
    for pos in offsets:
        out.extend(f"{pos:010d} 00000 n \n".encode())
    out.extend(f"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n{start}\n%%EOF".encode())
    return io.BytesIO(out)


class Workflow(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()
        self.auth = {"X-Library-Token": TOKEN}

    def post(self, path, **data):
        return self.client.post(path, headers=self.auth, data=data)

    def test_local_writeback(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "研究记录.xlsx"
            book = Workbook()
            book.active.append(["题目", "年份"])
            book.save(path)
            before = path.read_bytes()
            local = {"local_path": str(path)}
            local["revision"] = self.post("/layout", **local).json["revision"]
            values = json.dumps({"1": {"text": "Paper A"}})
            owner = path.with_name("~$" + path.name)
            owner.touch()
            self.assertEqual(self.post("/export", values=values, **local).status_code, 423)
            self.assertEqual(before, path.read_bytes())
            owner.unlink()
            # A separate process or tab may be writing the same file.
            from local_workbook import exclusive_writer
            with exclusive_writer(path):
                self.assertEqual(self.post("/export", values=values, **local).status_code, 409)
            first = self.post("/export", values=values, **local)
            self.assertEqual(first.status_code, 200)
            self.assertEqual(Path(first.json["backup"]).read_bytes(), before)
            self.assertEqual(first.json["row"], 2)
            second_values = json.dumps({"1": {"text": "Paper B"}})
            self.assertEqual(self.post("/export", values=second_values, **local).status_code, 409)
            local["revision"] = first.json["revision"]
            self.assertEqual(self.post("/export", values=values, **local).status_code, 400)
            second = self.post("/export", values=second_values, **local)
            self.assertEqual(second.json["row"], 3)
            self.assertEqual(list(load_workbook(path).active.values)[1:], [("Paper A", None), ("Paper B", None)])
            book = load_workbook(path)
            book.active["B2"] = 2026
            book.save(path)
            edited = path.read_bytes()
            local["revision"] = second.json["revision"]
            self.assertEqual(self.post("/format", **local).status_code, 409)
            self.assertEqual(path.read_bytes(), edited)
            local["revision"] = self.post("/layout", **local).json["revision"]
            self.assertEqual(self.post("/format", **local).status_code, 200)
            self.assertEqual(load_workbook(path).active["B2"].value, 2026)

    def test_template(self):
        self.assertEqual(self.client.get("/").status_code, 200)
        self.assertEqual(self.client.post("/layout").status_code, 403)
        self.assertIn("研究方法", self.post("/layout").json["headers"].values())

    def test_custom_sheet(self):
        book = Workbook()
        book.active.title = "原始数据"
        book.active["A1"] = "=1+1"
        sheet = book.create_sheet("心理学")
        sheet.append(["读书笔记"])
        sheet.append(["Title", "样本量", "DOI", "计算"])
        sheet.append(["Prior study", 80, None, "=B3*2"])
        file = io.BytesIO()
        book.save(file)
        data = {"sheet": "心理学", "row": "2"}
        def workbook():
            return (io.BytesIO(file.getvalue()), "my.xlsx")
        layout = self.post("/layout", book=workbook(), **data).json
        self.assertEqual(layout["headers"]["2"], "样本量")
        values = {"1":{"text":"Study A","highlights":[]}, "2":{"text":"120 participants","highlights":["120"]},
                  "3":{"text":"10.1234/ABC","highlights":[]}}
        with patch("model.complete", return_value=json.dumps(values)) as model:
            result = self.post("/analyze", fields=json.dumps({"1":"Title","2":"样本量","3":"DOI"}),
                               focus="研究对象", paper=[(pdf("Study A tests memory recall in university students."),"paper.pdf"),
                                                    (pdf("Supplement reports 120 participants randomized equally."),"si.pdf")])
            self.assertEqual(result.json["result"],values)
            self.assertIn("120 participants randomized", model.call_args.args[0])
        response = self.post("/export", book=workbook(), values=json.dumps(values), **data)
        self.assertEqual(response.status_code,200)
        updated = load_workbook(io.BytesIO(response.data), rich_text=True)
        self.assertEqual(updated["原始数据"]["A1"].value,"=1+1")
        self.assertEqual(updated["心理学"]["D4"].value,"=B4*2")
        self.assertTrue(updated["心理学"]["B4"].value[0].font.b)
        file = io.BytesIO(response.data)
        values["1"]["text"]="Other title"
        values["3"]["text"]="https://doi.org/10.1234/abc"
        self.assertIn("第 4 行", self.post("/export",book=workbook(),values=json.dumps(values),**data).json["error"])
        values["3"]["text"]=""
        response=self.post("/export",book=workbook(),values=json.dumps(values),**data)
        again=load_workbook(io.BytesIO(response.data))
        self.assertEqual([again["心理学"][key].value for key in ("A4","A5")],["Study A","Other title"])

    def test_export_layout(self):
        book = Workbook()
        sheet = book.active
        sheet.append(["年份", "题目", "主要发现"])
        sheet.append([2018, "A short title", "一行。"])
        book.create_sheet("其他").append(["原样"])
        buf = io.BytesIO()
        book.save(buf)
        buf.seek(0)
        summary = "明确区分电子转移过程和后续化学反应。" * 10 + "\nSecond paragraph."
        values = {"1": {"text": "2025"}, "3": {"text": summary, "highlights": ["电子转移"]}}
        response = self.post("/export", book=(buf, "library.xlsx"), values=json.dumps(values))
        self.assertEqual(response.status_code, 200)
        saved = load_workbook(io.BytesIO(response.data), rich_text=True)
        sheet = saved.active
        for ref in ("A1", "C1", "B2", "A3", "C3"):
            align = sheet[ref].alignment
            self.assertEqual((align.horizontal, align.vertical, align.wrap_text), ("center", "center", True))
        self.assertLess(sheet.column_dimensions["A"].width, sheet.column_dimensions["C"].width)
        self.assertGreater(sheet.row_dimensions[3].height, sheet.row_dimensions[2].height)
        self.assertEqual(sheet["A1"].fill.fgColor.rgb, "FF1F3864")
        self.assertEqual(sheet["A1"].font.color.rgb, "FFFFFFFF")
        self.assertEqual(sheet["B2"].font.color.rgb, "FFC00000")
        self.assertEqual((sheet["C3"].font.name, sheet["C3"].font.sz), ("等线", 11))
        self.assertEqual(sheet["B3"].border.bottom.style, "thin")
        self.assertEqual([sheet.column_dimensions[c].width for c in "ABC"], [12, 40, 50])
        self.assertEqual(sheet.row_dimensions[1].height, 32.1)
        self.assertFalse(sheet.sheet_view.showGridLines)
        self.assertEqual(str(sheet["C3"].value), summary)
        self.assertTrue(sheet["C3"].value[1].font.b)
        self.assertIsNone(saved["其他"]["A1"].alignment.horizontal)

    def test_custom_materials(self):
        book=Workbook()
        book.active.append(["电极材料","表征方法"])
        buf=io.BytesIO()
        book.save(buf)
        buf.seek(0)
        result=self.post("/export",book=(buf,"materials.xlsx"),values=json.dumps({"2":{"text":"=literal","highlights":[]}}))
        sheet=load_workbook(io.BytesIO(result.data)).active
        self.assertEqual(sheet["B2"].data_type,"s")
        self.assertIsNone(sheet["A2"].value)

if __name__ == "__main__":
    unittest.main()

