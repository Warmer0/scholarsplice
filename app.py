import argparse
from copy import copy
from io import BytesIO
import json
import math
import os
import re
import secrets
from threading import Timer
import unicodedata
import webbrowser
from zipfile import ZipFile

from flask import Flask, abort, g, jsonify, render_template, request, send_file
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from werkzeug.exceptions import HTTPException
from werkzeug.serving import make_server

from local_workbook import (WorkbookConflict, choose_workbook, commit_workbook,
                            read_source, revision, workbook_path)
from model import summarize

app = Flask(__name__)
app.config.update(MAX_CONTENT_LENGTH=100 * 1024**2, TRUSTED_HOSTS=["localhost", "127.0.0.1"])
TOKEN = secrets.token_urlsafe(32)
DEFAULT_HEADERS = ["题目", "作者", "年份", "期刊", "DOI", "研究问题", "研究方法", "主要发现", "局限性", "对我研究的启发"]


@app.before_request
def protect():
    if request.method == "POST" and request.headers.get("X-Library-Token") != TOKEN:
        abort(403)


@app.errorhandler(ValueError)
def invalid(exc):
    return jsonify(error=str(exc)), 400


@app.errorhandler(WorkbookConflict)
def conflict(exc):
    return jsonify(error=str(exc)), 409


@app.errorhandler(PermissionError)
def inaccessible(exc):
    return jsonify(error="无法访问或写入工作簿。请先在 Excel / WPS 中保存并关闭它，并确认文件和目录允许写入，然后重试。"), 423


@app.errorhandler(HTTPException)
def http_error(exc):
    return jsonify(error="文件总大小超过 100 MB。" if exc.code == 413 else exc.description), exc.code


@app.route("/")
def home():
    return render_template("index.html", token=TOKEN, default_path=app.config.get("DEFAULT_WORKBOOK", ""), provider=os.getenv("LIT_MODEL") or "Codex CLI")


@app.post("/choose-local")
def choose_local():
    return jsonify(path=choose_workbook(request.form.get("initial", "")))


def get_book():
    upload = request.files.get("book")
    local = request.form.get("local_path")
    if local:
        if upload:
            raise ValueError("只能选择一个目标工作簿。")
        path = workbook_path(local)
        content = read_source(path)
        version = revision(content)
        if request.endpoint in {"export", "format_existing"} and version != request.form.get("revision"):
            raise WorkbookConflict("文件已被修改，请点“重新读取工作簿”，核对后再保存。")
        g.local_path, g.source, g.revision = path, content, version
        stream = BytesIO(content)
    elif upload:
        if not upload.filename.lower().endswith(".xlsx"):
            raise ValueError("请选择 .xlsx 工作簿。")
        stream = upload.stream
    else:
        book = Workbook()
        sheet = book.active
        sheet.title = "文献库"
        sheet.append(DEFAULT_HEADERS)
        sheet.freeze_panes = "A2"
        return book
    try:
        with ZipFile(stream) as archive:
            if sum(entry.file_size for entry in archive.infolist()) > 200 * 1024**2:
                raise ValueError("工作簿解压后超过 200 MB。")
        stream.seek(0)
        return load_workbook(stream, rich_text=True)
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError("无法读取工作簿，请检查格式或密码。") from exc


def layout(book):
    name = request.form.get("sheet") or book.active.title
    if name not in book.sheetnames:
        raise ValueError("工作表不存在。")
    sheet = book[name]
    row = int(request.form.get("row", "1"))
    if not 1 <= row <= 500 or sheet.max_column > 500 or sheet.max_row * sheet.max_column > 2000000:
        raise ValueError("支持前 500 行的表头和最多 500 列、200 万个单元格的工作表。")
    headers = {str(c.column): str(c.value).strip() for c in sheet[row] if c.value is not None and str(c.value).strip()}
    return sheet, row, headers


@app.post("/layout")
def inspect():
    book = get_book()
    sheet, _, headers = layout(book)
    return jsonify(sheets=book.sheetnames, sheet=sheet.title, headers=headers, revision=g.get("revision"))


@app.post("/analyze")
def analyze():
    fields = json.loads(request.form["fields"])
    files = request.files.getlist("paper")
    if not files or not 1 <= len(files) <= 8 or not isinstance(fields, dict) or not 1 <= len(fields) <= 100:
        raise ValueError("请选择正文、最多 7 份补充 PDF 和 1–100 个栏目。")
    if any(not f.filename.lower().endswith(".pdf") for f in files):
        raise ValueError("正文及补充材料均须为 PDF。")
    result, notes = summarize(files, fields, request.form.get("focus", ""))
    return jsonify(result=result, notes=notes)


def identity(label, value):
    label = re.sub(r"[\s_]", "", label.casefold())
    value = unicodedata.normalize("NFKC", str(value or "")).casefold().strip()
    if label in {"doi", "文献doi", "doi链接"}:
        doi = re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "", value)
        return doi if doi.startswith("10.") else ""
    if label in {"题目", "标题", "论文标题", "文献题目", "文献标题", "title", "papertitle", "articletitle"}:
        return "".join(c for c in value if c.isalnum() and value not in {"未报告","无","unknown","n/a"})
    return ""


def styled(text, phrases):
    ranges = []
    for phrase in phrases:
        if phrase and (start := text.find(phrase)) >= 0:
            ranges.append((start, start + len(phrase)))
    if not ranges:
        return text
    font = InlineFont(rFont="等线", sz=11, b=True, color="FFC00000")
    result = CellRichText()
    pos = 0
    for start, end in sorted(ranges):
        if end <= pos:
            continue
        if start > pos:
            result.append(text[pos:start])
        result.append(TextBlock(font, text[max(pos, start):end]))
        pos = end
    if pos < len(text):
        result.append(text[pos:])
    return result


def display_width(text):
    # Excel column widths are roughly digit widths in the normal font.
    return sum(2 if unicodedata.east_asian_width(ch) in {"W", "F"} else 1
               for ch in text if not unicodedata.combining(ch))


def cell_lines(cell):
    if cell.data_type == "f":
        # The workbook has no calculated value when loaded for editing.
        return ["00000000"]
    return str(cell.value).expandtabs(4).split("\n")


def wrapped_lines(line, capacity):
    # Keep Latin words together; CJK characters provide individual wrap points.
    occupied = 0
    lines = 1
    for token in re.findall(r"[A-Za-z0-9]+|.", line):
        size = display_width(token)
        if occupied and occupied + size > capacity:
            lines += 1
            occupied = 0
        occupied += size
        if occupied > capacity:
            extra = (occupied - 1) // capacity
            lines += extra
            occupied -= extra * capacity
    return lines


TITLE_LABELS = {"题目", "标题", "论文题目", "文献题目", "文献标题", "论文标题", "title", "papertitle", "articletitle"}
REFERENCE_WIDTHS = {
    **dict.fromkeys(TITLE_LABELS, 40),
    **dict.fromkeys(("主题", "关键词", "keywords", "topic"), 20),
    **dict.fromkeys(("作者", "author", "authors"), 24),
    **dict.fromkeys(("发表年份", "年份", "year"), 12),
    **dict.fromkeys(("期刊", "journal"), 18),
    **dict.fromkeys(("摘要", "研究内容", "研究问题", "主要发现", "abstract", "findings"), 50),
    **dict.fromkeys(("研究方法", "研究思路", "方法", "methods"), 48),
    **dict.fromkeys(("自我思考", "对我研究的启发", "局限性", "limitations"), 46),
    **dict.fromkeys(("doi", "文献doi", "doi链接"), 30),
}
HEADER_FONT = Font(name="等线", size=12, bold=True, color="FFFFFFFF")
BODY_FONT = Font(name="等线", size=11, color="FF000000")
TITLE_FONT = Font(name="等线", size=11, color="FFC00000")
HEADER_FILL = PatternFill("solid", fgColor="FF1F3864")
BODY_FILL = PatternFill()
RULE = Side(style="thin", color="FFD0D7E2")
CELL_BORDER = Border(left=RULE, right=RULE, top=RULE, bottom=RULE)
CENTERED = Alignment(horizontal="center", vertical="center", wrap_text=True)


def fit_library(sheet, first_row, last_row, headers):
    columns = [int(key) for key in headers]
    labels = {index: re.sub(r"[\s_]", "", headers[str(index)].casefold()) for index in columns}
    widths = {}
    sheet.sheet_view.showGridLines = False
    if not sheet.freeze_panes:
        sheet.freeze_panes = f"A{first_row + 1}"
    # Grouped columns share width and visibility in the XLSX format.
    groups = {i: dim for dim in sheet.column_dimensions.values()
              if dim.min and dim.max and dim.min < dim.max
              for i in columns if dim.min <= i <= dim.max}
    for index in columns:
        letter = get_column_letter(index)
        dimension = groups.get(index) or sheet.column_dimensions[letter]
        if dimension.hidden:
            continue
        if index not in groups and labels[index] in REFERENCE_WIDTHS:
            dimension.width = REFERENCE_WIDTHS[labels[index]]
        elif index not in groups:
            widest = 0
            for row in range(first_row, last_row + 1):
                cell = sheet.cell(row, index)
                if cell.value is None:
                    continue
                scale = (cell.font.sz or 11) / 11
                widest = max(widest, max(display_width(line) for line in cell_lines(cell)) * scale)
            # Compact metadata, more space for paragraphs, bounded horizontal scrolling.
            dimension.width = max(9, min(50, math.ceil(widest * 1.08) + 4))
        widths[index] = dimension.width

    for row in range(first_row, last_row + 1):
        if not any(sheet.cell(row, index).value is not None for index in columns):
            continue
        height = 0
        header = row == first_row
        for index in columns:
            cell = sheet.cell(row, index)
            if isinstance(cell, MergedCell):
                continue
            cell.font = HEADER_FONT if header else TITLE_FONT if labels[index] in TITLE_LABELS else BODY_FONT
            cell.fill = HEADER_FILL if header else BODY_FILL
            cell.border = CELL_BORDER
            cell.alignment = CENTERED
            if index in widths and cell.value is not None:
                size = cell.font.sz
                capacity = max(1, int((widths[index] - 2) * 11 / (size * 1.08)))
                lines = sum(wrapped_lines(line, capacity) for line in cell_lines(cell))
                height = max(height, math.ceil(lines * size * 1.45) + 6)
        if height:
            sheet.row_dimensions[row].height = min(409, max(32.1 if header else 22, height))


@app.post("/export")
def export():
    book = get_book()
    sheet, header_row, headers = layout(book)
    values = json.loads(request.form["values"])
    if not values or not set(values) <= headers.keys() or not any(v["text"].strip() for v in values.values()):
        raise ValueError("请至少填写一个当前工作表的栏目。")
    keys = {k: identity(headers[k], v["text"]) for k, v in values.items()}
    last = header_row
    for cells in sheet.iter_rows(min_row=header_row + 1):
        if any(c.value is not None for c in cells):
            last = cells[0].row
        for key, value in keys.items():
            if value and identity(headers[key], cells[int(key)-1].value) == value:
                raise ValueError(f"第 {cells[0].row} 行已有相同的{headers[key]}。")
    row = last + 1
    if sheet.protection.sheet or any(r.min_row <= row <= r.max_row for r in sheet.merged_cells.ranges):
        raise ValueError("目标行受保护或包含合并单元格，请选择普通数据表。")
    for key, label in headers.items():
        cell = sheet.cell(row, int(key))
        prev = sheet.cell(last, int(key))
        if last > header_row:
            cell._style = copy(prev._style)
        if key not in values:
            if last > header_row and prev.data_type == "f":
                cell.value = Translator(prev.value, origin=prev.coordinate).translate_formula(cell.coordinate)
            continue
        text = values[key]["text"].strip()
        if len(text) > 32767:
            raise ValueError(f"“{label}”超过 Excel 单元格长度限制。")
        if label.casefold() in {"年份","发表年份","year"} and re.fullmatch(r"[12]\d{3}", text):
            cell.value = int(text)
        elif text:
            cell.value = styled(text, values[key].get("highlights", []))
            if isinstance(cell.value, str):
                cell.data_type = "s"
    fit_library(sheet, header_row, row, headers)
    return finish_book(book, row)


@app.post("/format")
def format_existing():
    if not request.files.get("book") and not request.form.get("local_path"):
        raise ValueError("请选择需要排版的工作簿。")
    book = get_book()
    sheet, header_row, headers = layout(book)
    if not headers or sheet.protection.sheet:
        raise ValueError("请选择有表头且允许编辑的工作表。")
    fit_library(sheet, header_row, sheet.max_row, headers)
    return finish_book(book)


def finish_book(book, row=None):
    output = BytesIO()
    book.save(output)
    if g.get("local_path"):
        data = output.getvalue()
        try:
            backup = commit_workbook(g.local_path, g.source, data)
        except PermissionError:
            raise
        except OSError as exc:
            raise ValueError(f"保存失败，请检查文件位置和磁盘空间。{exc}") from exc
        return jsonify(path=str(g.local_path), backup=str(backup), revision=revision(data), row=row)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name="literature-library.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=0, help="默认自动选择空闲端口")
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--workbook", help="启动时选中的本地 .xlsx 工作簿")
    args = parser.parse_args()
    app.config["DEFAULT_WORKBOOK"] = str(workbook_path(args.workbook)) if args.workbook else ""
    server = make_server("127.0.0.1", args.port, app, threaded=True)
    url = f"http://127.0.0.1:{server.server_port}"
    print(f"ScholarSplice  {url}  （Ctrl+C 退出）", flush=True)
    if not args.no_browser:
        Timer(0.3, webbrowser.open, args=(url,)).start()
    server.serve_forever()

