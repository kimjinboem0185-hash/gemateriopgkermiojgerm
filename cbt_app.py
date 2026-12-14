import html as html_lib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import unicodedata
from datetime import datetime
from pathlib import Path

import webview
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor


IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"

FIRST_PAGE_LINES = 31
NEXT_PAGE_LINES = 33
CHARS_PER_LINE_UNITS = 49.0  # A4 인쇄 시 한 줄 한글 약 49자 기준
DEFAULT_DOCX_FONT = "Apple SD Gothic Neo" if IS_MAC else "맑은 고딕"

USER_HOME = os.path.expanduser("~")
DEFAULT_DOWNLOADS_DIR = os.path.join(USER_HOME, "Downloads")
if not os.path.isdir(DEFAULT_DOWNLOADS_DIR):
    DEFAULT_DOWNLOADS_DIR = USER_HOME

CONFIG_PATH = os.path.join(USER_HOME, ".barexam_cbt_config.json")
RECOVERY_PATH = os.path.join(USER_HOME, ".barexam_cbt_autosave.json")
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0) if IS_WIN else 0

_CACHED_BROWSER: tuple[str | None, str] | None = None


def subproc_extra_kwargs() -> dict:
    return {"creationflags": CREATE_NO_WINDOW} if IS_WIN else {}


def total_lines_for_pages(pages: int) -> int:
    pages = max(1, int(pages))
    return FIRST_PAGE_LINES + (pages - 1) * NEXT_PAGE_LINES


def page_line_range(page_no: int) -> tuple[int, int]:
    """page_no (1-based)의 (전체 누적 시작 줄번호, 해당 쪽 줄 수) 반환"""
    if page_no <= 1:
        return 1, FIRST_PAGE_LINES
    start = FIRST_PAGE_LINES + (page_no - 2) * NEXT_PAGE_LINES + 1
    return start, NEXT_PAGE_LINES


def load_config() -> dict:
    default_cfg = {
        "saveDir": DEFAULT_DOWNLOADS_DIR,
        "examNo": "2026000001",
        "studentName": "홍길동",
    }
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                if saved.get("saveDir") and os.path.isdir(saved["saveDir"]):
                    default_cfg["saveDir"] = saved["saveDir"]
                if saved.get("examNo"):
                    default_cfg["examNo"] = saved["examNo"]
                if saved.get("studentName"):
                    default_cfg["studentName"] = saved["studentName"]
        except Exception:
            pass
    return default_cfg


def save_config(cfg: dict):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|]', "_", name).strip()
    return cleaned or "모의시험"


def char_width_units(ch: str) -> float:
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    return 0.50


def wrap_line(text: str, max_units: float = CHARS_PER_LINE_UNITS) -> list[str]:
    if not text:
        return [""]
    lines = []
    cur = []
    cur_w = 0.0
    for ch in text:
        w = char_width_units(ch)
        if cur and (cur_w + w > max_units):
            lines.append("".join(cur))
            cur = [ch]
            cur_w = w
        else:
            cur.append(ch)
            cur_w += w
    if cur or not lines:
        lines.append("".join(cur))
    return lines


# ================= DOCX XML 스타일 유틸 =================
def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=0, bottom=0, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, **kwargs):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge, spec in kwargs.items():
        tag = qn(f"w:{edge}")
        existing = tcBorders.find(tag)
        if existing is not None:
            tcBorders.remove(existing)
        el = OxmlElement(f"w:{edge}")
        for k, v in spec.items():
            el.set(qn(f"w:{k}"), str(v))
        tcBorders.append(el)


def set_table_fixed_layout(table):
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)


def set_run_korean_font(run, font_name=DEFAULT_DOCX_FONT, size_pt=9.8, bold=False, color_rgb=None):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)


def export_to_docx(payload: dict, filepath: str):
    """
    인쇄용 답안지 양식과 동일한 DOCX 생성:
    - 문항별 1쪽: 상단 6열 표(시험명|시험과목|문형|문항번호|수험번호|이름) + 31줄 답안 칸
    - 문항별 2쪽~: 상단 표 없이 33줄 답안 칸
    - 우측 바깥 홀수 줄 번호: 페이지마다 1부터 시작 (1, 3, 5, ...)
    """
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Mm(210)
        sec.page_height = Mm(297)
        sec.top_margin = Mm(12)
        sec.bottom_margin = Mm(9)
        sec.left_margin = Mm(15)
        sec.right_margin = Mm(11)

    title = payload.get("title") or "모의시험"
    subject = payload.get("subject") or "연습문제"
    exam_type = payload.get("examType") or "사례형"
    exam_no = payload.get("examNo") or ""
    student_name = payload.get("studentName") or ""

    align_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }

    no_border = {"val": "none", "sz": "0", "color": "auto"}
    box_border = {"val": "single", "sz": "6", "color": "333333"}
    row_border = {"val": "single", "sz": "4", "color": "555555"}

    is_first_page = True

    for q in payload.get("questions", []):
        wrapped_rows = []
        for item in q.get("lines", []):
            txt = item.get("text", "")
            aln = item.get("align", "left")
            for sub in wrap_line(txt, CHARS_PER_LINE_UNITS):
                wrapped_rows.append((sub, aln))

        total_pages = max(1, int(q.get("pages", 4)))
        max_lines = total_lines_for_pages(total_pages)
        wrapped_rows = wrapped_rows[:max_lines]

        for p_idx in range(total_pages):
            if not is_first_page:
                doc.add_page_break()
            is_first_page = False

            page_no = p_idx + 1
            start_line, rows_on_page = page_line_range(page_no)

            if page_no == 1:
                hdr = doc.add_table(rows=2, cols=6)
                hdr.autofit = False
                set_table_fixed_layout(hdr)
                col_widths = [Mm(62), Mm(25), Mm(17), Mm(19), Mm(32), Mm(21)]
                headers = ["시험명", "시험과목", "문형", "문항번호", "수험번호", "이름"]
                values = [title, subject, exam_type, f"제 {q['num']}문", exam_no, student_name]

                for r_i, row_vals in enumerate((headers, values)):
                    hdr.rows[r_i].height = Pt(23)
                    hdr.rows[r_i].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
                    for c_i in range(6):
                        cell = hdr.cell(r_i, c_i)
                        cell.width = col_widths[c_i]
                        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                        set_cell_margins(cell, top=20, bottom=20, left=40, right=40)
                        set_cell_borders(cell, top=box_border, bottom=box_border, left=box_border, right=box_border)
                        if r_i == 0:
                            set_cell_shading(cell, "EAEAEA")
                        p = cell.paragraphs[0]
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(0)
                        run = p.add_run(row_vals[c_i])
                        set_run_korean_font(run, size_pt=9.3, bold=(r_i == 0), color_rgb=(20, 20, 20))

                gap = doc.add_paragraph()
                gap.paragraph_format.space_before = Pt(0)
                gap.paragraph_format.space_after = Pt(8)
                gap.paragraph_format.line_spacing = Pt(6)

            grid = doc.add_table(rows=rows_on_page, cols=2)
            grid.autofit = False
            set_table_fixed_layout(grid)
            row_h_pt = 21.6 if page_no == 1 else 21.9

            for r in range(rows_on_page):
                global_line_no = start_line + r
                page_line_no = r + 1  # 매 페이지 1부터 시작
                row = grid.rows[r]
                row.height = Pt(row_h_pt)
                row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

                txt_cell = row.cells[0]
                num_cell = row.cells[1]
                txt_cell.width = Mm(176)
                num_cell.width = Mm(8)
                txt_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                num_cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP

                set_cell_margins(txt_cell, top=0, bottom=0, left=95, right=95)
                set_cell_margins(num_cell, top=0, bottom=0, left=45, right=0)

                top_b = box_border if r == 0 else row_border
                bot_b = box_border if r == rows_on_page - 1 else row_border
                set_cell_borders(txt_cell, top=top_b, bottom=bot_b, left=box_border, right=box_border)
                set_cell_borders(num_cell, top=no_border, bottom=no_border, left=box_border, right=no_border)

                tp = txt_cell.paragraphs[0]
                tp.paragraph_format.space_before = Pt(0)
                tp.paragraph_format.space_after = Pt(0)
                arr_idx = global_line_no - 1
                if arr_idx < len(wrapped_rows):
                    line_txt, aln = wrapped_rows[arr_idx]
                    tp.alignment = align_map.get(aln, WD_ALIGN_PARAGRAPH.LEFT)
                    if line_txt:
                        tr = tp.add_run(line_txt)
                        set_run_korean_font(tr, size_pt=9.6, color_rgb=(20, 20, 20))

                np = num_cell.paragraphs[0]
                np.alignment = WD_ALIGN_PARAGRAPH.LEFT
                np.paragraph_format.space_before = Pt(0)
                np.paragraph_format.space_after = Pt(0)
                if page_line_no % 2 == 1:
                    nr = np.add_run(str(page_line_no))
                    set_run_korean_font(nr, size_pt=6.8, color_rgb=(80, 80, 80))

            fp = doc.add_paragraph()
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fp.paragraph_format.space_before = Pt(5)
            fp.paragraph_format.space_after = Pt(0)
            fr = fp.add_run(f"{page_no}/{total_pages}")
            set_run_korean_font(fr, size_pt=9.5, color_rgb=(30, 30, 30))

    doc.save(filepath)


# ================= 크로스플랫폼 PDF 변환 엔진 (경로 캐싱 + 고속 변환) =================
def convert_docx_to_pdf_via_win_word(docx_path: str, pdf_path: str) -> tuple[bool, str]:
    if not IS_WIN:
        return False, "Windows 전용"

    ps_script = r"""
$ErrorActionPreference = 'Stop'
$docx = [System.IO.Path]::GetFullPath($env:CBT_DOCX_PATH)
$pdf  = [System.IO.Path]::GetFullPath($env:CBT_PDF_PATH)
$word = $null
$doc  = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($docx, $false, $true, $false)
    $doc.ExportAsFixedFormat($pdf, 17)
} finally {
    if ($doc -ne $null) { try { $doc.Close($false) } catch {} }
    if ($word -ne $null) { try { $word.Quit($false) } catch {} }
}
"""
    env = os.environ.copy()
    env["CBT_DOCX_PATH"] = os.path.abspath(docx_path)
    env["CBT_PDF_PATH"] = os.path.abspath(pdf_path)

    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            env=env,
            capture_output=True,
            text=True,
            timeout=25,
            **subproc_extra_kwargs(),
        )
        if proc.returncode == 0 and os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
            return True, ""
        return False, (proc.stderr or proc.stdout or "Word 변환 실패").strip()
    except Exception as e:
        return False, str(e)


def convert_docx_to_pdf_via_libreoffice(docx_path: str, pdf_path: str) -> tuple[bool, str]:
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    soffice = next((p for p in candidates if os.path.exists(p)), None) or shutil.which("soffice")
    if not soffice:
        return False, "LibreOffice 미설치"

    tmp_dir = tempfile.mkdtemp(prefix="cbt_lo_")
    try:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp_dir, os.path.abspath(docx_path)],
            capture_output=True,
            text=True,
            timeout=25,
            **subproc_extra_kwargs(),
        )
        expected = os.path.join(tmp_dir, Path(docx_path).stem + ".pdf")
        if proc.returncode == 0 and os.path.exists(expected) and os.path.getsize(expected) > 0:
            shutil.copyfile(expected, pdf_path)
            return True, ""
        return False, (proc.stderr or proc.stdout or "LibreOffice 변환 실패").strip()
    except Exception as e:
        return False, str(e)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def convert_docx_to_pdf_via_mac_word(docx_path: str, pdf_path: str) -> tuple[bool, str]:
    if not IS_MAC:
        return False, "macOS 전용"
    if not (
        os.path.exists("/Applications/Microsoft Word.app")
        or os.path.exists(os.path.expanduser("~/Applications/Microsoft Word.app"))
    ):
        return False, "macOS MS Word 미설치"

    applescript = """
on run argv
    set inPath to POSIX file (item 1 of argv)
    set outPath to POSIX file (item 2 of argv) as text
    tell application "Microsoft Word"
        set docObj to open inPath read only true
        save as docObj file name outPath file format format PDF
        close docObj saving no
    end tell
end run
"""
    try:
        proc = subprocess.run(
            ["osascript", "-e", applescript, os.path.abspath(docx_path), os.path.abspath(pdf_path)],
            capture_output=True,
            text=True,
            timeout=30,
        )
        if proc.returncode == 0 and os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
            return True, ""
        return False, (proc.stderr or proc.stdout or "Mac Word 변환 실패").strip()
    except Exception as e:
        return False, str(e)


def find_headless_browser() -> tuple[str | None, str]:
    global _CACHED_BROWSER
    if _CACHED_BROWSER is not None:
        return _CACHED_BROWSER

    if IS_MAC:
        app_bins = [
            ("Google Chrome", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            ("Microsoft Edge", "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
            ("Naver Whale", "/Applications/Whale.app/Contents/MacOS/Whale"),
            ("Brave", "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser"),
            ("Chromium", "/Applications/Chromium.app/Contents/MacOS/Chromium"),
        ]
        user_apps = os.path.expanduser("~/Applications")
        for label, full_path in app_bins:
            if os.path.exists(full_path):
                _CACHED_BROWSER = (full_path, label)
                return _CACHED_BROWSER
            alt_path = full_path.replace("/Applications", user_apps, 1)
            if os.path.exists(alt_path):
                _CACHED_BROWSER = (alt_path, label)
                return _CACHED_BROWSER
    elif IS_WIN:
        local_app = os.environ.get("LOCALAPPDATA", "")
        win_bins = [
            ("Edge", r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
            ("Edge", r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
            ("Edge", os.path.join(local_app, r"Microsoft\Edge\Application\msedge.exe")),
            ("Chrome", r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
            ("Chrome", r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
            ("Chrome", os.path.join(local_app, r"Google\Chrome\Application\chrome.exe")),
            ("Whale", r"C:\Program Files\Naver\Naver Whale\Application\whale.exe"),
            ("Whale", os.path.join(local_app, r"Naver\Naver Whale\Application\whale.exe")),
            ("Brave", r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe"),
        ]
        for label, full_path in win_bins:
            if full_path and os.path.exists(full_path):
                _CACHED_BROWSER = (full_path, label)
                return _CACHED_BROWSER

    for cmd in ("google-chrome", "msedge", "chrome", "chromium", "whale"):
        found = shutil.which(cmd)
        if found:
            _CACHED_BROWSER = (found, cmd)
            return _CACHED_BROWSER

    _CACHED_BROWSER = (None, "")
    return _CACHED_BROWSER


def build_printable_html(payload: dict) -> str:
    title = html_lib.escape(payload.get("title") or "모의시험")
    subject = html_lib.escape(payload.get("subject") or "연습문제")
    exam_type = html_lib.escape(payload.get("examType") or "사례형")
    exam_no = html_lib.escape(payload.get("examNo") or "")
    student_name = html_lib.escape(payload.get("studentName") or "")

    pages_html = []

    for q in payload.get("questions", []):
        wrapped_rows = []
        for item in q.get("lines", []):
            txt = item.get("text", "")
            aln = item.get("align", "left")
            for sub in wrap_line(txt, CHARS_PER_LINE_UNITS):
                wrapped_rows.append((sub, aln))

        total_pages = max(1, int(q.get("pages", 4)))
        max_lines = total_lines_for_pages(total_pages)
        wrapped_rows = wrapped_rows[:max_lines]

        for p_idx in range(total_pages):
            page_no = p_idx + 1
            start_line, rows_on_page = page_line_range(page_no)
            row_h_mm = "7.75mm" if page_no == 1 else "7.9mm"

            hdr_html = ""
            if page_no == 1:
                hdr_html = f"""
                <table class="info-tbl">
                  <colgroup>
                    <col style="width:35.2%">
                    <col style="width:14.2%">
                    <col style="width:9.7%">
                    <col style="width:10.8%">
                    <col style="width:18.2%">
                    <col style="width:11.9%">
                  </colgroup>
                  <tr class="info-head">
                    <th>시험명</th><th>시험과목</th><th>문형</th>
                    <th>문항번호</th><th>수험번호</th><th>이름</th>
                  </tr>
                  <tr class="info-val">
                    <td>{title}</td><td>{subject}</td><td>{exam_type}</td>
                    <td>제 {q['num']}문</td><td>{exam_no}</td><td>{student_name}</td>
                  </tr>
                </table>
                """

            rows_html = []
            for r in range(rows_on_page):
                global_line_no = start_line + r
                page_line_no = r + 1  # 매 페이지 1부터 시작
                arr_idx = global_line_no - 1
                line_txt = ""
                aln = "left"
                if arr_idx < len(wrapped_rows):
                    line_txt, aln = wrapped_rows[arr_idx]
                if aln not in ("left", "center", "right", "justify"):
                    aln = "left"
                num_txt = str(page_line_no) if (page_line_no % 2 == 1) else ""
                safe_txt = html_lib.escape(line_txt).replace(" ", "&nbsp;") if line_txt else "&nbsp;"
                rows_html.append(
                    f'<tr style="height:{row_h_mm};">'
                    f'<td class="ans-cell" style="text-align:{aln};">{safe_txt}</td>'
                    f'<td class="num-cell">{num_txt}</td>'
                    f'</tr>'
                )

            pages_html.append(f"""
            <div class="page">
              {hdr_html}
              <table class="grid-tbl">{''.join(rows_html)}</table>
              <div class="page-footer">{page_no}/{total_pages}</div>
            </div>
            """)

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>{title} - 답안지 인쇄</title>
<style>
  @page {{ size: A4 portrait; margin: 0; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: 'Apple SD Gothic Neo', 'Malgun Gothic', '맑은 고딕', 'AppleGothic', sans-serif;
    color: #141414;
    background: #fff;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  .page {{
    width: 210mm;
    height: 297mm;
    padding: 11mm 10mm 8mm 14mm;
    position: relative;
    page-break-after: always;
    overflow: hidden;
  }}
  .page:last-child {{ page-break-after: auto; }}
  .info-tbl {{
    width: 177mm;
    border-collapse: collapse;
    table-layout: fixed;
    margin-bottom: 5mm;
  }}
  .info-tbl th, .info-tbl td {{
    border: 0.75pt solid #333;
    text-align: center;
    vertical-align: middle;
    height: 8mm;
    font-size: 9.3pt;
    padding: 0 2mm;
    overflow: hidden;
    white-space: nowrap;
  }}
  .info-head th {{ background: #eaeaea; font-weight: 700; }}
  .grid-tbl {{
    width: 186mm;
    border-collapse: collapse;
    table-layout: fixed;
  }}
  .ans-cell {{
    width: 177mm;
    border: 0.55pt solid #555;
    border-left: 0.8pt solid #333;
    border-right: 0.8pt solid #333;
    padding: 0 2.5mm;
    font-size: 9.6pt;
    vertical-align: middle;
    white-space: nowrap;
    overflow: hidden;
  }}
  .grid-tbl tr:first-child .ans-cell {{ border-top: 0.8pt solid #333; }}
  .grid-tbl tr:last-child .ans-cell {{ border-bottom: 0.8pt solid #333; }}
  .num-cell {{
    width: 9mm;
    border: none;
    padding-left: 1.5mm;
    font-size: 6.8pt;
    color: #505050;
    vertical-align: top;
    text-align: left;
  }}
  .page-footer {{
    position: absolute;
    left: 14mm;
    width: 177mm;
    bottom: 6.5mm;
    text-align: center;
    font-size: 9.5pt;
    color: #1e1e1e;
  }}
</style>
</head>
<body>
{''.join(pages_html)}
</body>
</html>
"""


def export_to_pdf_via_browser(payload: dict, pdf_path: str) -> tuple[bool, str, str]:
    browser, label = find_headless_browser()
    if not browser:
        return False, "", "Chrome/Edge/웨일 브라우저 미설치"

    tmp_dir = tempfile.mkdtemp(prefix="cbt_pdf_")
    tmp_html = os.path.join(tmp_dir, "sheet.html")
    tmp_pdf = os.path.join(tmp_dir, "sheet.pdf")
    try:
        with open(tmp_html, "w", encoding="utf-8") as f:
            f.write(build_printable_html(payload))

        file_uri = Path(tmp_html).as_uri()
        flags = ("--headless", "--headless=new") if IS_MAC else ("--headless=new", "--headless")
        last_err = ""
        for headless_flag in flags:
            cmd = [
                browser,
                headless_flag,
                "--disable-gpu",
                "--no-first-run",
                "--no-default-browser-check",
                "--no-pdf-header-footer",
                f"--print-to-pdf={tmp_pdf}",
                file_uri,
            ]
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=18,
                **subproc_extra_kwargs(),
            )
            if os.path.exists(tmp_pdf) and os.path.getsize(tmp_pdf) > 0:
                shutil.copyfile(tmp_pdf, pdf_path)
                return True, label, ""
            last_err = (proc.stderr or proc.stdout or f"returncode={proc.returncode}").strip()

        return False, "", last_err or f"{label} PDF 출력 실패"
    except Exception as e:
        return False, "", str(e)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def export_to_pdf_smart(
    payload: dict, docx_path: str, pdf_path: str, prefer_word: bool = True
) -> tuple[bool, str, str]:
    errors = []

    if IS_WIN:
        if prefer_word:
            ok, err = convert_docx_to_pdf_via_win_word(docx_path, pdf_path)
            if ok:
                return True, "Word(DOCX 직변환)", ""
            errors.append(f"Word: {err}")

        ok, label, err = export_to_pdf_via_browser(payload, pdf_path)
        if ok:
            return True, f"{label}(동일 양식)", ""
        errors.append(f"Browser: {err}")

        ok, err = convert_docx_to_pdf_via_libreoffice(docx_path, pdf_path)
        if ok:
            return True, "LibreOffice", ""
        errors.append(f"LibreOffice: {err}")
        return False, "", " / ".join(errors)

    # macOS / Linux: 고속 브라우저 헤드리스 우선 -> LibreOffice -> Mac Word
    ok, label, err = export_to_pdf_via_browser(payload, pdf_path)
    if ok:
        return True, f"{label}(동일 양식)", ""
    errors.append(f"Browser: {err}")

    ok, err = convert_docx_to_pdf_via_libreoffice(docx_path, pdf_path)
    if ok:
        return True, "LibreOffice", ""
    errors.append(f"LibreOffice: {err}")

    if IS_MAC and prefer_word:
        ok, err = convert_docx_to_pdf_via_mac_word(docx_path, pdf_path)
        if ok:
            return True, "MS Word(Mac)", ""
        errors.append(f"Mac Word: {err}")

    return False, "", " / ".join(errors)


class CBTBridge:
    def __init__(self):
        self.window = None
        self.config = load_config()
        self._io_lock = threading.Lock()

    def attach_window(self, window):
        self.window = window

    def get_config(self):
        self.config = load_config()
        return self.config

    def save_user_info(self, exam_no: str, student_name: str):
        if exam_no and exam_no.strip():
            self.config["examNo"] = exam_no.strip()
        if student_name and student_name.strip():
            self.config["studentName"] = student_name.strip()
        save_config(self.config)
        return {"ok": True}

    def choose_save_dir(self):
        if not self.window:
            return {"ok": False, "error": "창이 준비되지 않았습니다."}
        try:
            dialog_enum = getattr(webview, "FileDialog", None)
            folder_flag = dialog_enum.FOLDER if dialog_enum else webview.FOLDER_DIALOG
            result = self.window.create_file_dialog(folder_flag, directory=self.config["saveDir"])
            if result and len(result) > 0 and os.path.isdir(result[0]):
                self.config["saveDir"] = result[0]
                save_config(self.config)
                return {"ok": True, "saveDir": result[0]}
            return {"ok": False, "cancelled": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def autosave_fast(self, export_payload: dict, full_state: dict):
        """1분마다 초경량 복구파일 + .cbt 자동저장 (맥북 부하·종료 지연 방지)"""
        now_str = datetime.now().strftime("%H:%M:%S")
        save_dir = self.config.get("saveDir") or DEFAULT_DOWNLOADS_DIR
        os.makedirs(save_dir, exist_ok=True)

        def _worker():
            with self._io_lock:
                try:
                    with open(RECOVERY_PATH, "w", encoding="utf-8") as f:
                        json.dump(full_state, f, ensure_ascii=False, indent=2)

                    stamp = export_payload.get("sessionStamp") or datetime.now().strftime("%Y%m%d_%H%M")
                    base_name = sanitize_filename(f"{export_payload.get('title', '모의시험')}_{stamp}_자동저장")
                    cbt_path = os.path.join(save_dir, f"{base_name}.cbt")
                    with open(cbt_path, "w", encoding="utf-8") as cf:
                        json.dump(full_state, cf, ensure_ascii=False, indent=2)
                except Exception:
                    pass

        threading.Thread(target=_worker, daemon=True).start()
        return {"ok": True, "time": now_str, "saveDir": save_dir}

    def load_latest_autosave(self):
        if not os.path.exists(RECOVERY_PATH):
            return {"found": False}
        try:
            with open(RECOVERY_PATH, "r", encoding="utf-8") as f:
                return {"found": True, "payload": json.load(f)}
        except Exception:
            return {"found": False}

    def open_saved_answer_file(self):
        if not self.window:
            return {"ok": False, "error": "창이 준비되지 않았습니다."}
        try:
            dialog_enum = getattr(webview, "FileDialog", None)
            open_flag = dialog_enum.OPEN if dialog_enum else webview.OPEN_DIALOG
            save_dir = self.config.get("saveDir") or DEFAULT_DOWNLOADS_DIR
            try:
                result = self.window.create_file_dialog(
                    open_flag,
                    directory=save_dir,
                    allow_multiple=False,
                    file_types=("CBT 답안 파일 (*.cbt;*.json)", "모든 파일 (*.*)"),
                )
            except Exception:
                result = self.window.create_file_dialog(
                    open_flag,
                    directory=save_dir,
                    allow_multiple=False,
                )
            if not result or len(result) == 0:
                return {"ok": False, "cancelled": True}

            chosen = result[0]
            with open(chosen, "r", encoding="utf-8") as f:
                data = json.load(f)

            if not isinstance(data, dict) or "questions" not in data:
                return {"ok": False, "error": "올바른 CBT 답안 파일 형식이 아닙니다."}

            return {"ok": True, "payload": data, "filename": os.path.basename(chosen)}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def export_answers(self, export_payload: dict, full_state: dict):
        """답안 저장(최종 제출) 시 지정 폴더에 .cbt / .docx / .pdf 동시 저장"""
        save_dir = self.config.get("saveDir") or DEFAULT_DOWNLOADS_DIR
        os.makedirs(save_dir, exist_ok=True)
        with self._io_lock:
            try:
                with open(RECOVERY_PATH, "w", encoding="utf-8") as f:
                    json.dump(full_state, f, ensure_ascii=False, indent=2)

                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                base_name = sanitize_filename(f"{export_payload.get('title', '모의시험')}_{ts}")
                cbt_path = os.path.join(save_dir, f"{base_name}.cbt")
                docx_path = os.path.join(save_dir, f"{base_name}.docx")
                pdf_path = os.path.join(save_dir, f"{base_name}.pdf")

                with open(cbt_path, "w", encoding="utf-8") as cf:
                    json.dump(full_state, cf, ensure_ascii=False, indent=2)
                export_to_docx(export_payload, docx_path)

                pdf_ok, pdf_method, pdf_err = export_to_pdf_smart(
                    export_payload, docx_path, pdf_path, prefer_word=True
                )

                fallback_html = ""
                if not pdf_ok:
                    fallback_html = os.path.join(save_dir, f"{base_name}_인쇄용.html")
                    with open(fallback_html, "w", encoding="utf-8") as hf:
                        hf.write(build_printable_html(export_payload))

                return {
                    "ok": True,
                    "cbt": cbt_path,
                    "docx": docx_path,
                    "pdf": pdf_path if pdf_ok else "",
                    "pdfOk": pdf_ok,
                    "pdfMethod": pdf_method,
                    "pdfError": pdf_err,
                    "fallbackHtml": fallback_html,
                    "folder": save_dir,
                }
            except Exception as e:
                return {"ok": False, "error": str(e)}

    def open_file_in_os(self, target_path: str):
        if not target_path or not os.path.exists(target_path):
            return {"ok": False}
        try:
            if IS_WIN:
                os.startfile(target_path)
            elif IS_MAC:
                subprocess.Popen(["open", target_path])
            else:
                subprocess.Popen(["xdg-open", target_path])
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def open_output_folder(self):
        save_dir = self.config.get("saveDir") or DEFAULT_DOWNLOADS_DIR
        os.makedirs(save_dir, exist_ok=True)
        return self.open_file_in_os(save_dir)

    def close_app(self):
        """macOS에서 창 종료 시 대기 지연 없이 즉시 종료"""
        def _fast_exit():
            try:
                if self.window:
                    self.window.destroy()
            except Exception:
                pass
            os._exit(0)

        threading.Timer(0.15, _fast_exit).start()
        return {"ok": True}


HTML_CODE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>변호사시험 CBT 답안 작성 프로그램</title>
<style>
  :root {
    --navy: #0b2d56;
    --sky-header: #dcebff;
    --bg: #eef2f6;
    --blue-accent: #1d4ed8;
    --even-page-bg: #e9f2fc;
    --border: #cfd8e3;
    --text-main: #0f172a;
    --line-h: 32px;
    --num-w: 64px;
    --paper-w: 742px; /* 실제 A4·한 줄 49자 정사이즈 비율 */
  }

  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body {
    width: 100%;
    height: 100%;
    font-family: 'Apple SD Gothic Neo', 'Malgun Gothic', '맑은 고딕', -apple-system, sans-serif;
    background: var(--bg);
    color: var(--text-main);
    overflow: hidden;
    user-select: none;
  }

  /* ================= 1. 사전 준비창 ================= */
  #setup-screen {
    position: fixed;
    inset: 0;
    background: #e6ecf3;
    display: flex;
    align-items: center;
    justify-content: center;
    z-index: 1000;
    padding: 18px;
    overflow-y: auto;
  }
  .setup-card {
    width: 100%;
    max-width: 580px;
    background: #fff;
    border-radius: 14px;
    box-shadow: 0 18px 45px rgba(15, 23, 42, 0.14);
    padding: 24px 28px 22px;
    position: relative;
    max-height: 94vh;
    overflow-y: auto;
  }
  .setup-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 16px;
    padding-bottom: 11px;
    border-bottom: 1px solid #e2e8f0;
  }
  .setup-header h1 { font-size: 19.5px; font-weight: 800; color: var(--navy); }
  .close-icon-btn {
    background: none;
    border: none;
    font-size: 20px;
    color: #475569;
    cursor: pointer;
    padding: 4px 8px;
    border-radius: 6px;
  }
  .close-icon-btn:hover { background: #f1f5f9; color: #0f172a; }

  .form-group { margin-bottom: 13px; }
  .form-row { display: grid; grid-template-columns: 1fr 1fr; gap: 11px; }
  .form-row-3 { display: grid; grid-template-columns: 1.3fr 1fr 0.9fr; gap: 10px; }
  .form-label {
    display: block;
    font-size: 12.5px;
    font-weight: 700;
    color: #1e293b;
    margin-bottom: 5px;
  }
  .form-input, .form-select {
    width: 100%;
    height: 39px;
    padding: 0 11px;
    border: 1.5px solid #cbd5e1;
    border-radius: 8px;
    font-size: 13.5px;
    font-family: inherit;
    color: #0f172a;
    background: #fff;
    outline: none;
  }
  .form-input:focus, .form-select:focus { border-color: var(--navy); }

  .path-picker-row { display: flex; gap: 8px; align-items: center; }
  .path-display {
    flex: 1;
    height: 39px;
    padding: 0 11px;
    border: 1.5px solid #cbd5e1;
    border-radius: 8px;
    background: #f8fafc;
    color: #334155;
    font-size: 12.5px;
    display: flex;
    align-items: center;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .btn-folder {
    height: 39px;
    padding: 0 13px;
    border: 1.5px solid #cbd5e1;
    border-radius: 8px;
    background: #fff;
    color: #0f172a;
    font-size: 13px;
    font-weight: 700;
    cursor: pointer;
    flex-shrink: 0;
    font-family: inherit;
  }
  .btn-folder:hover { background: #f1f5f9; }

  .q-pages-box {
    background: #f8fafc;
    border: 1px solid #e2e8f0;
    border-radius: 10px;
    padding: 10px 12px;
  }
  .q-pages-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(120px, 1fr));
    gap: 8px;
    margin-top: 8px;
  }
  .q-page-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    background: #fff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 6px 10px;
    font-size: 13px;
    font-weight: 600;
  }
  .q-page-item select {
    border: none;
    font-weight: 700;
    color: var(--navy);
    outline: none;
    background: transparent;
    cursor: pointer;
    font-size: 13px;
  }

  .load-banner {
    background: #f1f5f9;
    border: 1px dashed #94a3b8;
    border-radius: 10px;
    padding: 11px 13px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 14px;
  }
  .load-banner-txt { font-size: 12.5px; color: #334155; line-height: 1.45; }
  .load-banner-btns { display: flex; gap: 6px; flex-shrink: 0; }

  .setup-actions { display: flex; gap: 10px; margin-top: 14px; }
  .btn-primary {
    flex: 1;
    height: 43px;
    background: var(--navy);
    color: #fff;
    border: none;
    border-radius: 9px;
    font-size: 15px;
    font-weight: 700;
    cursor: pointer;
    font-family: inherit;
  }
  .btn-primary:hover { background: #143f75; }
  .btn-secondary {
    height: 35px;
    padding: 0 12px;
    background: #fff;
    color: #0f172a;
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    font-family: inherit;
  }
  .btn-secondary:hover { background: #e2e8f0; }

  /* ================= 2. 실제 CBT 본 시험 화면 ================= */
  #exam-screen {
    display: none;
    flex-direction: column;
    width: 100%;
    height: 100%;
  }

  /* 상단바: 슬림 폭, 한글 수험번호 굵게 / 숫자 얇게, 타이머 숫자 빨간색 */
  .top-bar {
    height: 40px;
    background: var(--navy);
    color: #fff;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0 18px;
    flex-shrink: 0;
    z-index: 50;
  }
  .top-left { display: flex; align-items: baseline; gap: 7px; min-width: 220px; }
  .exam-no-label { color: #facc15; font-size: 12px; font-weight: 700; }
  .exam-no-val { color: #fff; font-size: 14px; font-weight: 300; letter-spacing: 0.4px; }
  .exam-name-pill { color: #cbd5e1; font-size: 12px; font-weight: 400; margin-left: 4px; }

  .top-center {
    font-size: 14.5px;
    font-weight: 700;
    letter-spacing: -0.2px;
    text-align: center;
  }

  .top-right { display: flex; align-items: center; gap: 8px; min-width: 220px; justify-content: flex-end; }
  .timer-pill {
    height: 27px;
    padding: 0 12px;
    border-radius: 5px;
    background: #fff;
    color: #334155;
    font-size: 12px;
    font-weight: 600;
    display: inline-flex;
    align-items: center;
    gap: 5px;
    cursor: pointer;
    font-variant-numeric: tabular-nums;
  }
  .timer-val {
    color: #dc2626;
    font-weight: 800;
    font-size: 12.5px;
  }
  .timer-pill.warn { background: #fef2f2; }
  .timer-pill.danger { background: #fee2e2; }

  /* 메인 작업 공간: 실제 시험 화면처럼 중앙 정렬 */
  .workspace {
    flex: 1;
    position: relative;
    overflow-y: auto;
    overflow-x: auto;
    padding: 14px 48px 74px 72px;
    display: flex;
    justify-content: center;
    align-items: flex-start;
  }

  /* 좌측 사이드 툴바 (사진 비율에 맞춘 48px 슬림형) */
  .left-sidebar {
    position: fixed;
    left: 12px;
    top: 50px;
    bottom: 54px;
    width: 48px;
    background: #fff;
    border: 1px solid #d8e0ea;
    border-radius: 8px;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.05);
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    align-items: center;
    padding: 10px 0;
    z-index: 60;
  }
  .side-group {
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 6px;
    width: 100%;
  }
  .side-btn {
    width: 36px;
    height: 36px;
    border: none;
    background: transparent;
    border-radius: 6px;
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: center;
    color: #1e293b;
    font-size: 13px;
    font-weight: 700;
    transition: background 0.12s, color 0.12s;
  }
  .side-btn:hover { background: #f1f5f9; }
  .side-btn.active { background: #eff6ff; color: var(--blue-accent); }
  .side-btn svg {
    width: 19px;
    height: 19px;
    stroke: currentColor;
    fill: none;
    stroke-width: 2;
    stroke-linecap: round;
    stroke-linejoin: round;
  }

  .progress-pill {
    width: 38px;
    height: 21px;
    border: 1.5px solid #2563eb;
    border-radius: 4px;
    background: #eff6ff;
    color: #1d4ed8;
    font-size: 10.5px;
    font-weight: 800;
    display: flex;
    align-items: center;
    justify-content: center;
    font-variant-numeric: tabular-nums;
  }

  /* 정렬 팝업 */
  #align-popover {
    position: fixed;
    left: 68px;
    top: 132px;
    width: 46px;
    background: #fff;
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    box-shadow: 0 8px 24px rgba(15, 23, 42, 0.14);
    padding: 6px 0 8px;
    z-index: 95;
    display: none;
    flex-direction: column;
    align-items: center;
    gap: 4px;
  }
  #align-popover.open { display: flex; }
  .pop-close-x {
    border: none;
    background: none;
    font-size: 12px;
    color: #64748b;
    cursor: pointer;
    padding: 2px 6px;
  }
  .pop-close-x:hover { color: #0f172a; }

  /* 기호 팝업 */
  #symbol-popover {
    position: fixed;
    left: 68px;
    top: 276px;
    width: 214px;
    background: #fff;
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    box-shadow: 0 10px 28px rgba(15, 23, 42, 0.15);
    padding: 8px 10px 14px;
    z-index: 95;
    display: none;
  }
  #symbol-popover.open { display: block; }
  .sym-pop-head { display: flex; justify-content: flex-end; margin-bottom: 4px; }
  .symbol-grid { display: grid; grid-template-columns: repeat(5, 1fr); gap: 2px; }
  .sym-btn {
    height: 31px;
    border: none;
    background: transparent;
    border-radius: 4px;
    font-size: 14.5px;
    font-weight: 600;
    color: #0f172a;
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: inherit;
  }
  .sym-btn:hover { background: #eff6ff; color: var(--blue-accent); }

  /* 중앙 답안지: 실제 시험 비율(742px 본문) + 시각적 중앙 보정 */
  .sheet-scale-wrap {
    transform-origin: top center;
    transition: transform 0.12s ease-out;
  }
  .sheet-container {
    width: calc(var(--num-w) + var(--paper-w));
    margin-right: var(--num-w); /* 줄번호 폭만큼 우측 보정해 답안 종이를 화면 정중앙에 배치 */
    display: flex;
    flex-direction: column;
  }
  .sheet-3col-header {
    margin-left: var(--num-w);
    width: var(--paper-w);
    display: grid;
    grid-template-columns: 1fr 1fr 1fr;
    border-radius: 6px 6px 0 0;
    overflow: hidden;
    border: 1px solid #cbd5e1;
    border-bottom: none;
  }
  .h3-top {
    background: var(--navy);
    color: #fff;
    text-align: center;
    padding: 7px 4px;
    font-size: 13px;
    font-weight: 700;
    border-right: 1px solid rgba(255, 255, 255, 0.25);
  }
  .h3-top:last-child { border-right: none; }
  .h3-sub {
    background: var(--sky-header);
    color: #0b2d56;
    text-align: center;
    padding: 6px 4px;
    font-size: 13px;
    font-weight: 700;
    border-right: 1px solid #bfdbfe;
    border-bottom: 1px solid #cbd5e1;
  }
  .h3-sub:nth-child(6) { border-right: none; }

  .sheet-body-wrap {
    position: relative;
    width: calc(var(--num-w) + var(--paper-w));
    cursor: text;
  }
  .ruled-grid { width: calc(var(--num-w) + var(--paper-w)); pointer-events: none; }
  .ruled-row { display: flex; width: 100%; height: var(--line-h); align-items: center; }
  .ruled-row.odd-page .row-paper { background: #ffffff; }
  .ruled-row.even-page .row-paper { background: var(--even-page-bg); }

  .row-num {
    width: var(--num-w);
    padding-right: 10px;
    text-align: right;
    font-size: 10.5px;
    color: #64748b;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
    flex-shrink: 0;
  }
  .row-num.page-label { font-weight: 700; color: #334155; }
  .row-paper {
    width: var(--paper-w);
    height: 100%;
    border-left: 1px solid #cbd5e1;
    border-right: 1px solid #cbd5e1;
    border-bottom: 1px solid #e2e8f0;
  }

  #cbt-editor {
    position: absolute;
    top: 0;
    left: var(--num-w);
    width: var(--paper-w);
    min-height: var(--line-h);
    height: auto;
    padding: 0 16px;
    font-family: 'Apple SD Gothic Neo', 'Malgun Gothic', '맑은 고딕', sans-serif;
    font-size: 14.5px;
    line-height: var(--line-h);
    color: #0f172a;
    outline: none;
    background: transparent;
    white-space: pre-wrap;
    word-break: break-all;
    overflow-wrap: anywhere;
    user-select: text;
    caret-color: var(--navy);
  }
  #cbt-editor div, #cbt-editor p {
    margin: 0;
    padding: 0;
    min-height: var(--line-h);
    line-height: var(--line-h);
  }

  /* 하단 바 */
  .bottom-bar {
    position: fixed;
    left: 0;
    right: 0;
    bottom: 0;
    height: 46px;
    background: #dce3ec;
    border-top: 1px solid #c5d0de;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0 16px;
    z-index: 80;
  }
  .bottom-left-tabs { display: flex; align-items: center; gap: 6px; }
  .q-tab-btn {
    height: 31px;
    padding: 0 16px;
    border: 1px solid #b8c4d4;
    border-radius: 5px;
    background: #e9eef5;
    color: #334155;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    font-family: inherit;
  }
  .q-tab-btn:hover { background: #fff; }
  .q-tab-btn.active { background: var(--navy); color: #fff; border-color: var(--navy); }
  .bottom-center-info { font-size: 12px; color: #475569; font-weight: 600; }
  .bottom-right-actions { display: flex; align-items: center; gap: 8px; }
  .btn-bottom-navy {
    height: 31px;
    padding: 0 15px;
    border: none;
    border-radius: 5px;
    background: var(--navy);
    color: #fff;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    font-family: inherit;
  }
  .btn-bottom-navy:hover { background: #143f75; }

  #toast {
    position: fixed;
    bottom: 60px;
    left: 50%;
    transform: translateX(-50%);
    background: rgba(15, 23, 42, 0.92);
    color: #fff;
    padding: 9px 18px;
    border-radius: 999px;
    font-size: 13px;
    font-weight: 600;
    z-index: 2000;
    opacity: 0;
    pointer-events: none;
    transition: opacity 0.2s;
  }
  #toast.show { opacity: 1; }

  .modal-backdrop {
    position: fixed;
    inset: 0;
    background: rgba(15, 23, 42, 0.48);
    display: none;
    align-items: center;
    justify-content: center;
    z-index: 1500;
    padding: 20px;
  }
  .modal-backdrop.open { display: flex; }
  .modal-box {
    width: 500px;
    max-width: 95vw;
    background: #fff;
    border-radius: 12px;
    padding: 22px 24px;
    box-shadow: 0 20px 45px rgba(0,0,0,0.22);
    max-height: 85vh;
    display: flex;
    flex-direction: column;
  }
  .modal-box h3 { font-size: 17px; font-weight: 800; margin-bottom: 10px; color: var(--navy); }
  .modal-box p { font-size: 13.5px; color: #475569; line-height: 1.6; word-break: break-all; }
  .modal-btns { display: flex; flex-wrap: wrap; gap: 8px; justify-content: flex-end; margin-top: 18px; }
</style>
</head>
<body>

<!-- ==================== 1. 사전 준비창 ==================== -->
<div id="setup-screen">
  <div class="setup-card">
    <div class="setup-header">
      <h1>변호사시험 CBT 답안 작성 설정</h1>
      <button class="close-icon-btn" title="프로그램 종료" onclick="closeApp()">✕</button>
    </div>

    <div class="load-banner">
      <div class="load-banner-txt">
        <strong>이전에 작성하던 답안이 있나요?</strong><br>
        저장된 <code>.cbt</code> 파일을 열거나 최근 자동저장 내역을 바로 이어 쓸 수 있습니다.
      </div>
      <div class="load-banner-btns">
        <button type="button" class="btn-secondary" onclick="openSavedFileDialog()">파일 불러오기</button>
        <button type="button" class="btn-secondary" onclick="loadLatestDraft()">최근 자동저장</button>
      </div>
    </div>

    <div class="form-row-3">
      <div class="form-group">
        <label class="form-label">시험명</label>
        <input id="inp-title" class="form-input" type="text" placeholder="예: 모의시험" value="예행연습">
      </div>
      <div class="form-group">
        <label class="form-label">시험과목</label>
        <input id="inp-subject" class="form-input" list="subject-suggestions" placeholder="직접 입력 또는 선택" value="연습문제">
        <datalist id="subject-suggestions">
          <option value="연습문제">
          <option value="공법">
          <option value="형사법">
          <option value="민사법">
          <option value="선택과목">
        </datalist>
      </div>
      <div class="form-group">
        <label class="form-label">문형</label>
        <select id="inp-type" class="form-select">
          <option value="사례형">사례형</option>
          <option value="기록형">기록형</option>
        </select>
      </div>
    </div>

    <div class="form-row">
      <div class="form-group">
        <label class="form-label">수험번호</label>
        <input id="inp-examno" class="form-input" type="text" placeholder="예: 2026000001" value="2026000001">
      </div>
      <div class="form-group">
        <label class="form-label">이름</label>
        <input id="inp-name" class="form-input" type="text" placeholder="예: 홍길동" value="홍길동">
      </div>
    </div>

    <div class="form-row">
      <div class="form-group">
        <label class="form-label">제한시간 선택</label>
        <select id="inp-time" class="form-select" onchange="toggleCustomTime()">
          <option value="0">무제한</option>
          <option value="10">10분</option>
          <option value="60">60분</option>
          <option value="90">90분</option>
          <option value="120" selected>120분</option>
          <option value="180">180분</option>
          <option value="custom">직접 입력 (분)</option>
        </select>
      </div>
      <div class="form-group" id="custom-time-wrap" style="display:none;">
        <label class="form-label">직접 입력 (분)</label>
        <input id="inp-custom-min" class="form-input" type="number" min="1" max="360" value="120">
      </div>
      <div class="form-group">
        <label class="form-label">문항 수</label>
        <select id="inp-qcount" class="form-select" onchange="renderPageSelectors()">
          <option value="1">1문</option>
          <option value="2" selected>2문</option>
          <option value="3">3문</option>
          <option value="4">4문</option>
          <option value="5">5문</option>
        </select>
      </div>
    </div>

    <div class="form-group">
      <label class="form-label">문항별 답안 면수</label>
      <div class="q-pages-box">
        <div style="display:flex; justify-content:space-between; align-items:center; font-size:12px; color:#475569;">
          <span>각 문항별 페이지 수를 선택하세요.</span>
          <button type="button" style="border:none; background:none; color:#1d4ed8; font-weight:700; cursor:pointer;" onclick="applyAllPages(4)">전체 4쪽 맞춤</button>
        </div>
        <div id="q-pages-grid" class="q-pages-grid"></div>
      </div>
    </div>

    <div class="form-group">
      <label class="form-label">자동저장 및 제출 폴더</label>
      <div class="path-picker-row">
        <div id="save-dir-display" class="path-display" title="저장 폴더 경로">불러오는 중...</div>
        <button type="button" class="btn-folder" onclick="pickSaveDir()">폴더 변경</button>
      </div>
    </div>

    <div class="setup-actions">
      <button class="btn-primary" type="button" onclick="startExam()">시험 화면 시작하기</button>
    </div>
  </div>
</div>

<!-- ==================== 2. 실제 CBT 본 시험 화면 ==================== -->
<div id="exam-screen">
  <header class="top-bar">
    <div class="top-left">
      <span class="exam-no-label">수험번호</span>
      <span id="hdr-examno" class="exam-no-val">2026000001</span>
      <span id="hdr-name" class="exam-name-pill"></span>
    </div>
    <div id="hdr-center" class="top-center">예행연습 | 연습문제 (-)</div>
    <div class="top-right">
      <div id="timer-pill" class="timer-pill" title="클릭 시 타이머 일시정지/재개" onclick="toggleTimer()">
        <span>⏱ 남은 시간</span>
        <span id="timer-val" class="timer-val">02:00:00</span>
      </div>
    </div>
  </header>

  <aside class="left-sidebar">
    <div class="side-group">
      <button class="side-btn" title="되돌리기" onmousedown="event.preventDefault()" onclick="doUndo()">
        <svg viewBox="0 0 24 24"><path d="M9 14L4 9l5-5"/><path d="M20 20v-7a4 4 0 0 0-4-4H4"/></svg>
      </button>
      <button class="side-btn" title="다시실행" onmousedown="event.preventDefault()" onclick="doRedo()">
        <svg viewBox="0 0 24 24"><path d="M15 14l5-5-5-5"/><path d="M4 20v-7a4 4 0 0 1 4-4h12"/></svg>
      </button>
      <button id="btn-align-pop" class="side-btn" title="정렬" onmousedown="event.preventDefault()" onclick="toggleAlignPopover()">
        <svg viewBox="0 0 24 24"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="10" x2="15" y2="10"/><line x1="3" y1="14" x2="19" y2="14"/><line x1="3" y1="18" x2="13" y2="18"/></svg>
      </button>
      <button class="side-btn" title="복사 (내부 전용)" onmousedown="event.preventDefault()" onclick="doInternalCopy()">
        <svg viewBox="0 0 24 24"><rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
      </button>
      <button class="side-btn" title="잘라내기 (내부 전용)" onmousedown="event.preventDefault()" onclick="doInternalCut()">
        <svg viewBox="0 0 24 24"><circle cx="6" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><line x1="20" y1="4" x2="8.12" y2="15.88"/><line x1="14.47" y1="14.48" x2="20" y2="20"/><line x1="8.12" y1="8.12" x2="12" y2="12"/></svg>
      </button>
      <button class="side-btn" title="붙여넣기 (내부 전용)" onmousedown="event.preventDefault()" onclick="doInternalPaste()">
        <svg viewBox="0 0 24 24"><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><rect x="8" y="2" width="8" height="4" rx="1"/></svg>
      </button>
      <button id="btn-symbol" class="side-btn" title="기호 입력" onmousedown="event.preventDefault()" onclick="toggleSymbolPopover()">기호</button>
    </div>

    <div class="side-group">
      <button class="side-btn" title="확대" onmousedown="event.preventDefault()" onclick="changeZoom(0.08)">
        <svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.65" y2="16.65"/><line x1="11" y1="8" x2="11" y2="14"/><line x1="8" y1="11" x2="14" y2="11"/></svg>
      </button>
      <button class="side-btn" title="축소" onmousedown="event.preventDefault()" onclick="changeZoom(-0.08)">
        <svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.65" y2="16.65"/><line x1="8" y1="11" x2="14" y2="11"/></svg>
      </button>
      <button class="side-btn" title="보안 잠금 활성" onmousedown="event.preventDefault()" onclick="showToast('단축키 및 외부 복사·붙여넣기가 차단된 CBT 모드입니다.')">
        <svg viewBox="0 0 24 24"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>
      </button>
      <div id="progress-pill" class="progress-pill" title="현재 문항 분량 사용률">0%</div>
    </div>
  </aside>

  <div id="align-popover">
    <button class="pop-close-x" onmousedown="event.preventDefault()" onclick="toggleAlignPopover(false)">✕</button>
    <button class="side-btn" title="왼쪽 정렬" onmousedown="event.preventDefault()" onclick="doAlign('justifyLeft')">
      <svg viewBox="0 0 24 24"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="10" x2="15" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="3" y1="18" x2="15" y2="18"/></svg>
    </button>
    <button class="side-btn" title="가운데 정렬" onmousedown="event.preventDefault()" onclick="doAlign('justifyCenter')">
      <svg viewBox="0 0 24 24"><line x1="3" y1="6" x2="21" y2="6"/><line x1="6" y1="10" x2="18" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="6" y1="18" x2="18" y2="18"/></svg>
    </button>
    <button class="side-btn" title="오른쪽 정렬" onmousedown="event.preventDefault()" onclick="doAlign('justifyRight')">
      <svg viewBox="0 0 24 24"><line x1="3" y1="6" x2="21" y2="6"/><line x1="9" y1="10" x2="21" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="9" y1="18" x2="21" y2="18"/></svg>
    </button>
    <button class="side-btn" title="양쪽 정렬" onmousedown="event.preventDefault()" onclick="doAlign('justifyFull')">
      <svg viewBox="0 0 24 24"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="3" y1="18" x2="21" y2="18"/></svg>
    </button>
  </div>

  <div id="symbol-popover">
    <div class="sym-pop-head">
      <button class="pop-close-x" onmousedown="event.preventDefault()" onclick="toggleSymbolPopover(false)">✕</button>
    </div>
    <div id="symbol-grid" class="symbol-grid"></div>
  </div>

  <div class="workspace" id="workspace">
    <div class="sheet-scale-wrap" id="sheet-scale-wrap">
      <div class="sheet-container">
        <div class="sheet-3col-header">
          <div class="h3-top">시험과목</div>
          <div class="h3-top">문형</div>
          <div class="h3-top">문항 번호</div>
          <div id="h3-subject" class="h3-sub">연습문제</div>
          <div id="h3-type" class="h3-sub">사례형</div>
          <div id="h3-qnum" class="h3-sub">제1문</div>
        </div>

        <div class="sheet-body-wrap" id="sheet-body-wrap">
          <div id="ruled-grid" class="ruled-grid"></div>
          <div id="cbt-editor" contenteditable="true" spellcheck="false"></div>
        </div>
      </div>
    </div>
  </div>

  <footer class="bottom-bar">
    <div id="q-switcher" class="bottom-left-tabs"></div>
    <div id="bottom-status" class="bottom-center-info">0 / 130줄 (1쪽) · 0자 · 1분마다 자동저장</div>
    <div class="bottom-right-actions">
      <button class="btn-bottom-navy" onclick="openSubmitModal()">답안 저장</button>
      <button class="btn-secondary" style="height:31px;" onclick="openExitModal()">나가기</button>
    </div>
  </footer>
</div>

<!-- 답안 저장 확인 모달 -->
<div id="submit-modal" class="modal-backdrop">
  <div class="modal-box">
    <h3>답안을 저장할까요?</h3>
    <p>작성한 모든 문항이 설정된 폴더에 <strong>DOCX</strong>, <strong>PDF</strong>, 그리고 다시 불러올 수 있는 <strong>CBT(.cbt)</strong> 파일로 저장됩니다.</p>
    <div class="modal-btns">
      <button class="btn-secondary" style="height:38px;" onclick="closeModal('submit-modal')">취소</button>
      <button class="btn-primary" style="height:38px; flex:0 0 auto; padding:0 20px;" onclick="confirmSubmit()">저장하기</button>
    </div>
  </div>
</div>

<!-- 저장 완료 모달 -->
<div id="done-modal" class="modal-backdrop">
  <div class="modal-box">
    <h3>답안 저장 완료</h3>
    <p id="done-msg"></p>
    <div class="modal-btns">
      <button id="btn-open-fallback" class="btn-secondary" style="height:38px; display:none;" onclick="openFallbackHtml()">브라우저에서 PDF 인쇄</button>
      <button class="btn-secondary" style="height:38px;" onclick="openOutputFolder()">저장 폴더 열기</button>
      <button class="btn-primary" style="height:38px; flex:0 0 auto; padding:0 18px;" onclick="closeModal('done-modal')">계속 작성</button>
      <button class="btn-secondary" style="height:38px; color:#b91c1c;" onclick="closeApp()">프로그램 종료</button>
    </div>
  </div>
</div>

<!-- 종료 확인 모달 -->
<div id="exit-modal" class="modal-backdrop">
  <div class="modal-box">
    <h3>시험 화면을 나갈까요?</h3>
    <p>작성 내용은 자동저장되어 있으며, 준비창에서 언제든 다시 불러올 수 있습니다.</p>
    <div class="modal-btns">
      <button class="btn-secondary" style="height:38px;" onclick="closeModal('exit-modal')">취소</button>
      <button class="btn-secondary" style="height:38px;" onclick="backToSetup()">준비창으로</button>
      <button class="btn-primary" style="height:38px; flex:0 0 auto; padding:0 16px; background:#b91c1c;" onclick="closeApp()">앱 종료</button>
    </div>
  </div>
</div>

<div id="toast"></div>

<script>
  const SYMBOLS = [
    "①","②","③","④","⑤",
    "⑥","⑦","⑧","⑨","⑩",
    "Ⅰ","Ⅱ","Ⅲ","Ⅳ","Ⅴ",
    "Ⅵ","Ⅶ","Ⅷ","Ⅸ","Ⅹ",
    "ⅰ","ⅱ","ⅲ","ⅳ","ⅴ",
    "ⅵ","ⅶ","ⅷ","ⅸ","ⅹ",
    "「","」","『","』","§",
    "甲","乙","丙","丁","戊",
    "己","㎡"
  ];

  const FIRST_PAGE_LINES = 31;
  const NEXT_PAGE_LINES = 33;
  const LINE_HEIGHT = 32;

  function totalLinesForPages(pages) {
    const p = Math.max(1, parseInt(pages, 10) || 1);
    return FIRST_PAGE_LINES + (p - 1) * NEXT_PAGE_LINES;
  }

  function lineInfoForGlobalRow(r) {
    if (r <= FIRST_PAGE_LINES) {
      return { pageNo: 1, lineInPage: r };
    }
    const offset = r - FIRST_PAGE_LINES - 1;
    return {
      pageNo: 2 + Math.floor(offset / NEXT_PAGE_LINES),
      lineInPage: (offset % NEXT_PAGE_LINES) + 1
    };
  }

  let state = {
    title: "예행연습",
    examNo: "2026000001",
    studentName: "홍길동",
    subject: "연습문제",
    examType: "사례형",
    limitMinutes: 120,
    remainingSec: 120 * 60,
    timerRunning: true,
    sessionStamp: "",
    qCount: 2,
    currentQ: 1,
    questions: {}
  };

  let internalClipboard = "";
  let isComposing = false;
  let zoomScale = 1.0;
  let lastValidHtml = "";
  let historyTimer = null;
  let timerInterval = null;
  let autosaveInterval = null;
  let lastAutosaveLabel = "1분마다 자동저장";
  let lastFallbackHtmlPath = "";

  const editor = document.getElementById("cbt-editor");
  const sheetBodyWrap = document.getElementById("sheet-body-wrap");

  sheetBodyWrap.addEventListener("mousedown", (e) => {
    if (e.target !== editor && !editor.contains(e.target)) {
      e.preventDefault();
      placeCaretAtEnd(editor);
    }
  });

  function makeSessionStamp() {
    const d = new Date();
    const pad = n => String(n).padStart(2, "0");
    return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}_${pad(d.getHours())}${pad(d.getMinutes())}`;
  }

  function initUI() {
    const grid = document.getElementById("symbol-grid");
    SYMBOLS.forEach(sym => {
      const btn = document.createElement("button");
      btn.className = "sym-btn";
      btn.textContent = sym;
      btn.onmousedown = e => e.preventDefault();
      btn.onclick = () => insertTextAtCursor(sym);
      grid.appendChild(btn);
    });
    renderPageSelectors();
  }

  async function loadSavedConfig() {
    if (!window.pywebview || !window.pywebview.api) return;
    const cfg = await window.pywebview.api.get_config();
    if (cfg) {
      if (cfg.saveDir) {
        const el = document.getElementById("save-dir-display");
        el.textContent = cfg.saveDir;
        el.title = cfg.saveDir;
      }
      if (cfg.examNo) document.getElementById("inp-examno").value = cfg.examNo;
      if (cfg.studentName) document.getElementById("inp-name").value = cfg.studentName;
    }
  }

  window.addEventListener("pywebviewready", loadSavedConfig);

  async function pickSaveDir() {
    if (!window.pywebview || !window.pywebview.api) return;
    const res = await window.pywebview.api.choose_save_dir();
    if (res && res.ok && res.saveDir) {
      const el = document.getElementById("save-dir-display");
      el.textContent = res.saveDir;
      el.title = res.saveDir;
      showToast("저장 폴더가 변경되어 기억되었습니다.");
    }
  }

  function toggleCustomTime() {
    const val = document.getElementById("inp-time").value;
    document.getElementById("custom-time-wrap").style.display = (val === "custom") ? "block" : "none";
  }

  function renderPageSelectors() {
    const count = parseInt(document.getElementById("inp-qcount").value, 10);
    const grid = document.getElementById("q-pages-grid");
    grid.innerHTML = "";
    for (let i = 1; i <= count; i++) {
      const item = document.createElement("div");
      item.className = "q-page-item";
      item.innerHTML = `<span>제 ${i}문</span>`;
      const sel = document.createElement("select");
      sel.id = `q-page-sel-${i}`;
      for (let p = 1; p <= 12; p++) {
        const opt = document.createElement("option");
        opt.value = p;
        opt.textContent = `${p}쪽`;
        if (p === 4) opt.selected = true;
        sel.appendChild(opt);
      }
      item.appendChild(sel);
      grid.appendChild(item);
    }
  }

  function applyAllPages(p) {
    const count = parseInt(document.getElementById("inp-qcount").value, 10);
    for (let i = 1; i <= count; i++) {
      const sel = document.getElementById(`q-page-sel-${i}`);
      if (sel) sel.value = String(p);
    }
  }

  function showToast(msg) {
    const t = document.getElementById("toast");
    t.textContent = msg;
    t.classList.add("show");
    clearTimeout(t._timer);
    t._timer = setTimeout(() => t.classList.remove("show"), 2500);
  }

  // ==================== 시험 시작 ====================
  async function startExam(restored = null) {
    if (restored) {
      state = restored;
      if (!state.sessionStamp) state.sessionStamp = makeSessionStamp();
      if (!state.examNo) state.examNo = "2026000001";
      if (!state.studentName) state.studentName = "";
    } else {
      const title = document.getElementById("inp-title").value.trim() || "예행연습";
      const examNo = document.getElementById("inp-examno").value.trim() || "2026000001";
      const studentName = document.getElementById("inp-name").value.trim() || "";
      const subject = document.getElementById("inp-subject").value.trim() || "연습문제";
      const examType = document.getElementById("inp-type").value;
      const timeVal = document.getElementById("inp-time").value;
      let mins = 0;
      if (timeVal === "custom") {
        mins = Math.max(1, parseInt(document.getElementById("inp-custom-min").value, 10) || 120);
      } else {
        mins = parseInt(timeVal, 10) || 0;
      }
      const qCount = parseInt(document.getElementById("inp-qcount").value, 10);
      const questions = {};
      for (let i = 1; i <= qCount; i++) {
        const p = parseInt(document.getElementById(`q-page-sel-${i}`).value, 10) || 4;
        questions[i] = { pages: p, html: "", history: [""], hIdx: 0 };
      }
      state = {
        title, examNo, studentName, subject, examType,
        limitMinutes: mins,
        remainingSec: mins * 60,
        timerRunning: mins > 0,
        sessionStamp: makeSessionStamp(),
        qCount,
        currentQ: 1,
        questions
      };
      if (window.pywebview && window.pywebview.api) {
        window.pywebview.api.save_user_info(examNo, studentName);
      }
    }

    document.getElementById("setup-screen").style.display = "none";
    document.getElementById("exam-screen").style.display = "flex";

    document.getElementById("hdr-examno").textContent = state.examNo;
    document.getElementById("hdr-name").textContent = state.studentName ? `(${state.studentName})` : "";
    document.getElementById("hdr-center").textContent = `${state.title} | ${state.subject} (-)`;
    document.getElementById("h3-subject").textContent = state.subject;
    document.getElementById("h3-type").textContent = state.examType;

    renderQuestionTabs();
    loadQuestion(state.currentQ || 1);
    updateTimerDisplay();

    clearInterval(timerInterval);
    timerInterval = setInterval(() => {
      if (state.limitMinutes > 0 && state.timerRunning && state.remainingSec > 0) {
        state.remainingSec--;
        updateTimerDisplay();
        if (state.remainingSec === 0) {
          showToast("제한 시간이 종료되었습니다. 답안을 저장해 주세요.");
        }
      }
    }, 1000);

    clearInterval(autosaveInterval);
    autosaveInterval = setInterval(runAutosave, 60000);
  }

  function renderQuestionTabs() {
    const box = document.getElementById("q-switcher");
    box.innerHTML = "";
    for (let i = 1; i <= state.qCount; i++) {
      const btn = document.createElement("button");
      btn.className = "q-tab-btn" + (i === state.currentQ ? " active" : "");
      btn.textContent = `제 ${i}문`;
      btn.onclick = () => switchQuestion(i);
      box.appendChild(btn);
    }
  }

  function renderRuledGrid(pages) {
    const totalLines = totalLinesForPages(pages);
    const grid = document.getElementById("ruled-grid");
    let html = "";
    for (let r = 1; r <= totalLines; r++) {
      const { pageNo, lineInPage } = lineInfoForGlobalRow(r);
      const isStart = (lineInPage === 1);
      const pageToneClass = (pageNo % 2 === 1) ? "odd-page" : "even-page";

      // 매 페이지마다 1부터 시작: 1 (1쪽), 3, 5... / 1 (2쪽), 3, 5...
      let numText = "";
      if (isStart) numText = `${lineInPage} (${pageNo}쪽)`;
      else if (lineInPage % 2 === 1) numText = String(lineInPage);

      html += `
        <div class="ruled-row ${pageToneClass}">
          <div class="row-num${isStart ? ' page-label' : ''}">${numText}</div>
          <div class="row-paper"></div>
        </div>`;
    }
    grid.innerHTML = html;
  }

  function loadQuestion(qNum) {
    state.currentQ = qNum;
    const q = state.questions[qNum];
    renderRuledGrid(q.pages);
    editor.innerHTML = q.html || "";
    lastValidHtml = editor.innerHTML;
    document.getElementById("h3-qnum").textContent = `제${qNum}문`;
    renderQuestionTabs();
    updateStats();
    document.getElementById("workspace").scrollTop = 0;
    placeCaretAtEnd(editor);
  }

  function switchQuestion(qNum) {
    if (qNum === state.currentQ) return;
    state.questions[state.currentQ].html = editor.innerHTML;
    loadQuestion(qNum);
  }

  function updateTimerDisplay() {
    const pill = document.getElementById("timer-pill");
    const valEl = document.getElementById("timer-val");
    if (state.limitMinutes <= 0) {
      valEl.textContent = "무제한";
      pill.classList.remove("warn", "danger");
      return;
    }
    const h = String(Math.floor(state.remainingSec / 3600)).padStart(2, "0");
    const m = String(Math.floor((state.remainingSec % 3600) / 60)).padStart(2, "0");
    const s = String(state.remainingSec % 60).padStart(2, "0");
    valEl.textContent = `${h}:${m}:${s}`;
    pill.classList.remove("warn", "danger");
    if (state.remainingSec <= 300) pill.classList.add("danger");
    else if (state.remainingSec <= 600) pill.classList.add("warn");
  }

  function toggleTimer() {
    if (state.limitMinutes <= 0) return;
    state.timerRunning = !state.timerRunning;
    updateTimerDisplay();
    showToast(state.timerRunning ? "타이머가 재개되었습니다." : "타이머가 일시정지되었습니다.");
  }

  function getVisualLineCount() {
    const hasText = editor.innerText.replace(/\n/g, "").length > 0;
    const hasBlock = editor.querySelector("div, p, br") !== null;
    if (!hasText && !hasBlock) return 0;
    return Math.max(1, Math.round(editor.offsetHeight / LINE_HEIGHT));
  }

  function updateStats() {
    const q = state.questions[state.currentQ];
    const maxLines = totalLinesForPages(q.pages);
    const usedLines = getVisualLineCount();
    const curPage = usedLines === 0 ? 1 : Math.min(q.pages, lineInfoForGlobalRow(usedLines).pageNo);
    const curPageLine = usedLines === 0 ? 0 : lineInfoForGlobalRow(Math.min(usedLines, maxLines)).lineInPage;
    const pct = Math.min(100, Math.round((usedLines / maxLines) * 100));
    const raw = editor.innerText.replace(/\r/g, "");
    const chars = raw.replace(/\n/g, "").length;
    const charsNoSpace = raw.replace(/\s/g, "").length;

    document.getElementById("progress-pill").textContent = `${pct}%`;
    document.getElementById("bottom-status").textContent =
      `제${state.currentQ}문: ${curPage}쪽 ${curPageLine}줄 (총 ${usedLines}/${maxLines}줄) · 공백포함 ${chars.toLocaleString()}자 (제외 ${charsNoSpace.toLocaleString()}자) · ${lastAutosaveLabel}`;
  }

  function pushHistory(force = false) {
    const q = state.questions[state.currentQ];
    const curHtml = editor.innerHTML;
    q.html = curHtml;
    if (!force && q.history[q.hIdx] === curHtml) return;
    q.history = q.history.slice(0, q.hIdx + 1);
    q.history.push(curHtml);
    if (q.history.length > 100) q.history.shift();
    q.hIdx = q.history.length - 1;
  }

  function enforceLineLimit() {
    if (isComposing) return;
    const q = state.questions[state.currentQ];
    const maxLines = totalLinesForPages(q.pages);
    const used = getVisualLineCount();
    if (used > maxLines) {
      editor.innerHTML = lastValidHtml;
      placeCaretAtEnd(editor);
      showToast(`지정된 분량(${q.pages}쪽)을 초과할 수 없습니다.`);
    } else {
      lastValidHtml = editor.innerHTML;
      q.html = lastValidHtml;
      clearTimeout(historyTimer);
      historyTimer = setTimeout(() => pushHistory(), 350);
    }
    updateStats();
  }

  function placeCaretAtEnd(el) {
    el.focus();
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  editor.addEventListener("compositionstart", () => { isComposing = true; });
  editor.addEventListener("compositionend", () => {
    isComposing = false;
    enforceLineLimit();
  });
  editor.addEventListener("input", () => {
    if (!isComposing) enforceLineLimit();
    else updateStats();
  });

  // 보안: 단축키·외부 복붙·우클릭 차단 (단, macOS 한/영 전환 Ctrl+Space 허용)
  window.addEventListener("keydown", (e) => {
    const inExam = document.getElementById("exam-screen").style.display === "flex";
    if (!inExam) return;

    if (e.ctrlKey && !e.metaKey && (e.code === "Space" || e.key === " ")) {
      return;
    }

    const k = e.key.toLowerCase();
    if (["f5", "f11", "f12", "escape"].includes(k)) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    if (e.ctrlKey || e.metaKey) {
      e.preventDefault();
      e.stopPropagation();
      showToast("CBT 모드에서는 단축키가 차단됩니다. 좌측 툴바를 사용하세요.");
      return;
    }
    if (e.key === "Enter" && !isComposing) {
      const q = state.questions[state.currentQ];
      const maxLines = totalLinesForPages(q.pages);
      if (getVisualLineCount() >= maxLines) {
        e.preventDefault();
        showToast(`지정된 분량(${q.pages}쪽)에 도달했습니다.`);
        return;
      }
      setTimeout(() => { enforceLineLimit(); pushHistory(); }, 25);
    }
    if (e.key === "Tab") {
      e.preventDefault();
      insertTextAtCursor("  ");
    }
  }, true);

  ["copy", "cut", "paste", "drop", "contextmenu"].forEach(evt => {
    window.addEventListener(evt, (e) => {
      const inExam = document.getElementById("exam-screen").style.display === "flex";
      if (!inExam) return;
      e.preventDefault();
      e.stopPropagation();
      if (evt === "paste" || evt === "copy" || evt === "cut") {
        showToast("외부 복붙이 차단되어 있습니다. 좌측 툴바 버튼을 이용하세요.");
      }
    }, true);
  });

  // 좌측 툴바 기능
  function doUndo() {
    const q = state.questions[state.currentQ];
    if (q.hIdx > 0) {
      q.hIdx--;
      editor.innerHTML = q.history[q.hIdx];
      lastValidHtml = editor.innerHTML;
      q.html = lastValidHtml;
      updateStats();
    } else {
      showToast("더 이상 되돌릴 기록이 없습니다.");
    }
  }

  function doRedo() {
    const q = state.questions[state.currentQ];
    if (q.hIdx < q.history.length - 1) {
      q.hIdx++;
      editor.innerHTML = q.history[q.hIdx];
      lastValidHtml = editor.innerHTML;
      q.html = lastValidHtml;
      updateStats();
    } else {
      showToast("다시 실행할 기록이 없습니다.");
    }
  }

  function toggleAlignPopover(forceState = null) {
    const pop = document.getElementById("align-popover");
    const btn = document.getElementById("btn-align-pop");
    const show = (forceState !== null) ? forceState : !pop.classList.contains("open");
    pop.classList.toggle("open", show);
    btn.classList.toggle("active", show);
  }

  function doAlign(cmd) {
    editor.focus();
    document.execCommand(cmd, false, null);
    pushHistory(true);
  }

  function doInternalCopy() {
    const sel = window.getSelection();
    const text = sel ? sel.toString() : "";
    if (!text) { showToast("복사할 영역을 드래그해 선택하세요."); return; }
    internalClipboard = text;
    showToast("내부 클립보드에 복사되었습니다.");
  }

  function doInternalCut() {
    const sel = window.getSelection();
    const text = sel ? sel.toString() : "";
    if (!text) { showToast("잘라낼 영역을 드래그해 선택하세요."); return; }
    internalClipboard = text;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    enforceLineLimit();
    pushHistory(true);
    showToast("잘라내기 완료 (내부 클립보드 저장)");
  }

  function doInternalPaste() {
    if (!internalClipboard) { showToast("내부 클립보드가 비어 있습니다."); return; }
    insertTextAtCursor(internalClipboard);
  }

  function insertTextAtCursor(text) {
    editor.focus();
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !editor.contains(sel.anchorNode)) {
      placeCaretAtEnd(editor);
    }
    const curSel = window.getSelection();
    const range = curSel.getRangeAt(0);
    range.deleteContents();

    const lines = text.replace(/\r/g, "").split("\n");
    const frag = document.createDocumentFragment();
    lines.forEach((ln, idx) => {
      if (idx > 0) frag.appendChild(document.createElement("br"));
      frag.appendChild(document.createTextNode(ln));
    });
    const lastNode = frag.lastChild;
    range.insertNode(frag);

    if (lastNode) {
      const newRange = document.createRange();
      newRange.setStartAfter(lastNode);
      newRange.collapse(true);
      curSel.removeAllRanges();
      curSel.addRange(newRange);
    }
    enforceLineLimit();
    pushHistory(true);
  }

  function toggleSymbolPopover(forceState = null) {
    const pop = document.getElementById("symbol-popover");
    const btn = document.getElementById("btn-symbol");
    const show = (forceState !== null) ? forceState : !pop.classList.contains("open");
    pop.classList.toggle("open", show);
    btn.classList.toggle("active", show);
  }

  function changeZoom(delta) {
    zoomScale = Math.min(1.35, Math.max(0.75, +(zoomScale + delta).toFixed(2)));
    document.getElementById("sheet-scale-wrap").style.transform = `scale(${zoomScale})`;
  }

  function parseHtmlToAlignedLines(html) {
    const temp = document.createElement("div");
    temp.innerHTML = html || "";
    const results = [];

    function getAlign(el) {
      if (!el || el.nodeType !== 1) return "left";
      const ta = (el.style && el.style.textAlign) || el.getAttribute("align") || "";
      if (["center", "right", "justify"].includes(ta)) return ta;
      return "left";
    }

    if (temp.childNodes.length === 0) return [{ text: "", align: "left" }];

    temp.childNodes.forEach(node => {
      if (node.nodeType === 3) {
        node.textContent.split("\n").forEach(t => results.push({ text: t, align: "left" }));
      } else if (node.nodeType === 1) {
        const tag = node.tagName.toLowerCase();
        const align = getAlign(node);
        if (tag === "br") {
          results.push({ text: "", align: "left" });
        } else {
          const innerTxt = node.innerText.replace(/\r/g, "");
          if (innerTxt === "" || innerTxt === "\n") {
            results.push({ text: "", align });
          } else {
            innerTxt.split("\n").forEach(t => results.push({ text: t, align }));
          }
        }
      }
    });
    return results.length ? results : [{ text: "", align: "left" }];
  }

  function buildExportPayload() {
    state.questions[state.currentQ].html = editor.innerHTML;
    const qList = [];
    for (let i = 1; i <= state.qCount; i++) {
      const q = state.questions[i];
      qList.push({
        num: i,
        pages: q.pages,
        lines: parseHtmlToAlignedLines(q.html)
      });
    }
    return {
      title: state.title,
      examNo: state.examNo,
      studentName: state.studentName,
      subject: state.subject,
      examType: state.examType,
      sessionStamp: state.sessionStamp,
      questions: qList
    };
  }

  async function runAutosave() {
    if (!window.pywebview || !window.pywebview.api) return;
    const payload = buildExportPayload();
    const res = await window.pywebview.api.autosave_fast(payload, state);
    if (res && res.ok) {
      lastAutosaveLabel = `자동저장 완료 (${res.time})`;
      updateStats();
    }
  }

  async function loadLatestDraft() {
    if (!window.pywebview || !window.pywebview.api) return;
    const res = await window.pywebview.api.load_latest_autosave();
    if (!res || !res.found) { showToast("복구할 최근 자동저장 내역이 없습니다."); return; }
    startExam(res.payload);
    showToast("최근 자동저장 답안을 불러왔습니다.");
  }

  async function openSavedFileDialog() {
    if (!window.pywebview || !window.pywebview.api) return;
    const res = await window.pywebview.api.open_saved_answer_file();
    if (res && res.ok && res.payload) {
      startExam(res.payload);
      showToast(`'${res.filename}' 답안을 불러왔습니다.`);
    } else if (res && res.error) {
      showToast(res.error);
    }
  }

  function openSubmitModal() { document.getElementById("submit-modal").classList.add("open"); }
  function openExitModal() { document.getElementById("exit-modal").classList.add("open"); }
  function closeModal(id) { document.getElementById(id).classList.remove("open"); }

  async function confirmSubmit() {
    closeModal("submit-modal");
    showToast("DOCX 저장 및 PDF 변환 중입니다... (잠시만 기다려 주세요)");
    const payload = buildExportPayload();
    const res = await window.pywebview.api.export_answers(payload, state);
    if (res && res.ok) {
      lastFallbackHtmlPath = res.fallbackHtml || "";
      const fallbackBtn = document.getElementById("btn-open-fallback");
      fallbackBtn.style.display = (!res.pdfOk && lastFallbackHtmlPath) ? "inline-block" : "none";

      let pdfLine = "";
      if (res.pdfOk) {
        pdfLine = `<strong>PDF (${res.pdfMethod}):</strong> ${res.pdf}<br>`;
      } else {
        pdfLine = `<strong style="color:#b45309;">PDF 자동 변환 안내:</strong> Chrome/Edge/Word가 없어 인쇄용 HTML을 생성했습니다. 아래 [브라우저에서 PDF 인쇄] 버튼을 눌러 Cmd+P → PDF로 저장하세요.<br>`;
      }

      document.getElementById("done-msg").innerHTML =
        `답안지가 정상적으로 저장되었습니다.<br><br>` +
        `<strong>DOCX:</strong> ${res.docx}<br>` +
        pdfLine +
        `<strong>불러오기용 CBT:</strong> ${res.cbt}`;
      document.getElementById("done-modal").classList.add("open");
    } else {
      showToast("저장 오류: " + (res ? res.error : "알 수 없는 오류"));
    }
  }

  async function openFallbackHtml() {
    if (window.pywebview && window.pywebview.api && lastFallbackHtmlPath) {
      await window.pywebview.api.open_file_in_os(lastFallbackHtmlPath);
    }
  }

  async function openOutputFolder() {
    if (window.pywebview && window.pywebview.api) {
      await window.pywebview.api.open_output_folder();
    }
  }

  function backToSetup() {
    closeModal("exit-modal");
    clearInterval(timerInterval);
    clearInterval(autosaveInterval);
    document.getElementById("exam-screen").style.display = "none";
    document.getElementById("setup-screen").style.display = "flex";
    loadSavedConfig();
  }

  async function closeApp() {
    clearInterval(timerInterval);
    clearInterval(autosaveInterval);
    if (window.pywebview && window.pywebview.api) {
      await window.pywebview.api.close_app();
    } else {
      window.close();
    }
  }

  initUI();
</script>
</body>
</html>
"""


def main():
    bridge = CBTBridge()
    window = webview.create_window(
        title="변호사시험 CBT 답안 작성 프로그램",
        html=HTML_CODE,
        js_api=bridge,
        fullscreen=True,
        resizable=True if IS_MAC else False,
        background_color="#eef2f6",
    )
    bridge.attach_window(window)

    def _on_closed():
        threading.Timer(0.15, os._exit, args=(0,)).start()

    window.events.closed += _on_closed
    webview.start(debug=False)


if __name__ == "__main__":
    main()
