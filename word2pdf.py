"""
Word 轉 PDF 工具 (純 Python 版 v2)

將 ./source 資料夾中的 .docx / .doc 檔案轉換為 PDF，輸出至 ./result 資料夾。

特性：
  1. 100% 純 Python (PyMuPDF + 內建 zipfile/xml.etree)
  2. 完整中文支援 (微軟正黑體系統字型 + 字型子集化)
  3. 自動偵測檔案實際格式 (副檔名與內容可能不符)
  4. 自動處理 IRM/RMS 加密與舊版 .doc，產生說明 PDF
  5. 保留 docx 排版：
     - 多層編號列表（一、二、三... / 1. 2. 3...）
     - 段落縮排（依 pPr/ind/@left twips）
     - 行內樣式（粗體、底線、字級）
     - 段內換行（w:br）
     - 對齊（置中、靠右）

依賴：PyMuPDF (fitz)
"""

from __future__ import annotations

import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

try:
    import fitz  # PyMuPDF
except ImportError:
    print("錯誤：未安裝 PyMuPDF。請執行: pip install PyMuPDF")
    sys.exit(1)


SOURCE_DIR = Path("./source")
RESULT_DIR = Path("./result")

# 系統中文字型（微軟正黑體）
SYS_FONT_REGULAR = Path(r"C:\Windows\Fonts\msjh.ttc")
SYS_FONT_BOLD = Path(r"C:\Windows\Fonts\msjhbd.ttc")

# OOXML 主要命名空間
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 1 twip = 1/20 pt
TWIPS_PER_PT = 20.0


# ===========================================================================
# 檔案格式偵測
# ===========================================================================

def detect_format(path: Path) -> str:
    """偵測檔案實際格式: 'docx' | 'irm' | 'doc' | 'unknown'"""
    size = path.stat().st_size
    with open(path, "rb") as f:
        head = f.read(8)
        f.seek(0)
        chunk = f.read(min(65536, size))

    if head[:4] == b"PK\x03\x04":
        return "docx"
    if head[:4] == b"\xD0\xCF\x11\xE0":
        irm_marker = b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e"
        ds_marker = b"D\x00a\x00t\x00a\x00S\x00p\x00a\x00c\x00e\x00s"
        if irm_marker in chunk or ds_marker in chunk:
            return "irm"
        return "doc"
    return "unknown"


# ===========================================================================
# 編號格式輔助
# ===========================================================================

_CHN_DIGITS = "零一二三四五六七八九"


def chinese_numeral(n: int) -> str:
    """1 -> 一, 12 -> 十二, 25 -> 二十五，最大支援 99。"""
    if n <= 0:
        return str(n)
    if n < 10:
        return _CHN_DIGITS[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + _CHN_DIGITS[n - 10]
    if n < 100:
        t, o = divmod(n, 10)
        return _CHN_DIGITS[t] + "十" + (_CHN_DIGITS[o] if o else "")
    return str(n)


def lower_roman(n: int) -> str:
    """1 -> i, 4 -> iv, ..."""
    if n <= 0:
        return str(n)
    vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"),
            (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
            (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    out = []
    for v, s in vals:
        while n >= v:
            out.append(s)
            n -= v
    return "".join(out)


def format_marker(fmt: str, lvl_text: str, counters: list[int]) -> str:
    """
    將 lvlText 模板 (如 '%1、', '%2.') 套上目前計數值，
    並依 numFmt 將阿拉伯數字轉成中文/羅馬。
    counters[i] 為第 i 層的當前計數值。
    """
    if not lvl_text:
        return ""
    result = lvl_text
    # %1, %2, ..., %9 → 對應 counters[0..8]
    for idx in range(1, 10):
        token = f"%{idx}"
        if token not in result:
            continue
        if idx - 1 < len(counters):
            n = counters[idx - 1]
        else:
            n = 1

        if fmt in ("taiwaneseCountingThousand", "ideographTraditional",
                   "ideographLegalTraditional", "chineseCountingThousand",
                   "chineseCounting", "japaneseCounting"):
            sub = chinese_numeral(n)
        elif fmt == "lowerRoman":
            sub = lower_roman(n)
        elif fmt == "upperRoman":
            sub = lower_roman(n).upper()
        elif fmt == "lowerLetter":
            sub = chr(ord("a") + (n - 1) % 26)
        elif fmt == "upperLetter":
            sub = chr(ord("A") + (n - 1) % 26)
        elif fmt == "bullet":
            sub = ""  # bullet 直接用 lvlText 內的符號
        else:  # decimal 等
            sub = str(n)
        result = result.replace(token, sub)

    # bullet 格式：將私用區 wingdings 字元替換為一般項目符號
    bullet_map = {
        "\uF06C": "●", "\uF06E": "■", "\uF075": "◆",
        "\uF0A7": "▪", "\uF076": "◆",
    }
    for src, dst in bullet_map.items():
        result = result.replace(src, dst)

    return result


# ===========================================================================
# docx 解析
# ===========================================================================

@dataclass
class RunPiece:
    text: str = ""
    bold: bool = False
    italic: bool = False
    underline: bool = False
    size: float | None = None
    is_break: bool = False  # True 代表此為段內強制換行 (w:br)


@dataclass
class Paragraph:
    align: str = "left"            # left/center/right
    indent_left_pt: float = 0       # 整段左縮排（點）
    indent_first_pt: float = 0      # 首行額外縮排（正為內縮、負為突出 hanging）
    marker: str = ""                # 編號 / 項目符號文字（含 "、" 或 "."）
    marker_bold: bool = False
    runs: list[RunPiece] = field(default_factory=list)
    default_size: float = 11        # 段落內若無 sz 採用此值


def parse_numbering(numbering_xml: bytes) -> dict[str, dict[int, dict]]:
    """
    解析 numbering.xml，回傳 {numId: {ilvl: {numFmt, lvlText, ind_left, ind_hanging}}}
    """
    tree = ET.fromstring(numbering_xml)

    abstracts: dict[str, dict[int, dict]] = {}
    for an in tree.findall(f"{W_NS}abstractNum"):
        anId = an.get(f"{W_NS}abstractNumId")
        if anId is None:
            continue
        lvls: dict[int, dict] = {}
        for lvl in an.findall(f"{W_NS}lvl"):
            try:
                ilvl = int(lvl.get(f"{W_NS}ilvl", "0"))
            except (TypeError, ValueError):
                continue
            numFmt = lvl.find(f"{W_NS}numFmt")
            lvlText = lvl.find(f"{W_NS}lvlText")
            ind = lvl.find(f"{W_NS}pPr/{W_NS}ind")
            start = lvl.find(f"{W_NS}start")
            lvls[ilvl] = {
                "numFmt": numFmt.get(f"{W_NS}val") if numFmt is not None else "decimal",
                "lvlText": lvlText.get(f"{W_NS}val") if lvlText is not None else "%1.",
                "ind_left": ind.get(f"{W_NS}left") if ind is not None else None,
                "ind_hanging": ind.get(f"{W_NS}hanging") if ind is not None else None,
                "start": int(start.get(f"{W_NS}val", "1")) if start is not None else 1,
            }
        abstracts[anId] = lvls

    result: dict[str, dict[int, dict]] = {}
    for num in tree.findall(f"{W_NS}num"):
        numId = num.get(f"{W_NS}numId")
        anRef = num.find(f"{W_NS}abstractNumId")
        if numId is None or anRef is None:
            continue
        anId = anRef.get(f"{W_NS}val")
        if anId in abstracts:
            result[numId] = abstracts[anId]
    return result


def twips_to_pt(twips_str: str | None) -> float:
    if not twips_str:
        return 0.0
    try:
        return float(twips_str) / TWIPS_PER_PT
    except (TypeError, ValueError):
        return 0.0


def extract_runs_from_p(p_elem) -> list[RunPiece]:
    """從 <w:p> 抽取所有 run (含 break)"""
    pieces: list[RunPiece] = []
    for r in p_elem.findall(f"{W_NS}r"):
        rPr = r.find(f"{W_NS}rPr")
        bold = italic = underline = False
        size = None
        if rPr is not None:
            if rPr.find(f"{W_NS}b") is not None:
                bold = True
            if rPr.find(f"{W_NS}i") is not None:
                italic = True
            if rPr.find(f"{W_NS}u") is not None:
                underline = True
            sz = rPr.find(f"{W_NS}sz")
            if sz is not None:
                try:
                    size = int(sz.get(f"{W_NS}val", "22")) / 2
                except (TypeError, ValueError):
                    size = None

        # 子節點順序處理：t / tab / br
        for child in r:
            tag = child.tag.replace(W_NS, "")
            if tag == "t":
                pieces.append(RunPiece(text=child.text or "",
                                       bold=bold, italic=italic,
                                       underline=underline, size=size))
            elif tag == "tab":
                pieces.append(RunPiece(text="\t",
                                       bold=bold, italic=italic,
                                       underline=underline, size=size))
            elif tag == "br":
                pieces.append(RunPiece(is_break=True, bold=bold, size=size))
    return pieces


def extract_paragraphs(docx_path: Path) -> list[Paragraph]:
    """解析 .docx 為 Paragraph 列表"""
    with zipfile.ZipFile(docx_path) as z:
        with z.open("word/document.xml") as f:
            tree = ET.parse(f)
        # numbering.xml 可能不存在
        numbering_defs: dict[str, dict[int, dict]] = {}
        try:
            with z.open("word/numbering.xml") as nf:
                numbering_defs = parse_numbering(nf.read())
        except KeyError:
            pass

    body = tree.getroot().find(f"{W_NS}body")
    if body is None:
        return []

    paragraphs: list[Paragraph] = []
    # 計數器：{numId: [counter_lvl0, counter_lvl1, ...]}
    counters: dict[str, list[int]] = {}

    # 注意：iter 會遞迴進入表格 (<w:tbl>) 中的段落，這樣可以順便輸出表格內文字
    for p in body.iter(f"{W_NS}p"):
        para = Paragraph()
        pPr = p.find(f"{W_NS}pPr")

        if pPr is not None:
            # 對齊
            jc = pPr.find(f"{W_NS}jc")
            if jc is not None:
                v = jc.get(f"{W_NS}val", "left")
                para.align = {
                    "center": "center", "right": "right",
                    "both": "left", "left": "left",
                    "distribute": "left", "start": "left", "end": "right",
                }.get(v, "left")

            # 縮排
            ind = pPr.find(f"{W_NS}ind")
            ind_left_pt = 0.0
            ind_hanging_pt = 0.0
            ind_first_pt = 0.0
            if ind is not None:
                ind_left_pt = twips_to_pt(ind.get(f"{W_NS}left"))
                ind_hanging_pt = twips_to_pt(ind.get(f"{W_NS}hanging"))
                ind_first_pt = twips_to_pt(ind.get(f"{W_NS}firstLine"))

            # 編號
            numPr = pPr.find(f"{W_NS}numPr")
            if numPr is not None:
                ilvl_e = numPr.find(f"{W_NS}ilvl")
                numId_e = numPr.find(f"{W_NS}numId")
                try:
                    ilvl = int(ilvl_e.get(f"{W_NS}val", "0")) if ilvl_e is not None else 0
                except (TypeError, ValueError):
                    ilvl = 0
                numId = numId_e.get(f"{W_NS}val") if numId_e is not None else None

                if numId and numId in numbering_defs and numId != "0":
                    lvls = numbering_defs[numId]
                    lvl_def = lvls.get(ilvl)
                    if lvl_def is not None:
                        # 初始化 / 推進計數器
                        if numId not in counters:
                            counters[numId] = []
                        clist = counters[numId]
                        # 確保 list 長度足夠
                        while len(clist) <= ilvl:
                            # 初始為該層 start - 1
                            start_val = lvls.get(len(clist), {}).get("start", 1) - 1
                            clist.append(start_val)
                        clist[ilvl] += 1
                        # 重設較深層的計數
                        for deeper in range(ilvl + 1, len(clist)):
                            start_val = lvls.get(deeper, {}).get("start", 1) - 1
                            clist[deeper] = start_val

                        para.marker = format_marker(
                            lvl_def["numFmt"],
                            lvl_def["lvlText"],
                            clist,
                        )
                        para.marker_bold = True  # 編號預設加粗

                        # 若段落沒明確 ind/@left，採 numbering 定義
                        if ind_left_pt == 0:
                            ind_left_pt = twips_to_pt(lvl_def.get("ind_left"))
                        if ind_hanging_pt == 0:
                            ind_hanging_pt = twips_to_pt(lvl_def.get("ind_hanging"))

            # 套用縮排：indent_left_pt 為文字（連續行）的左邊距
            # indent_first_pt = first line 額外位移
            # hanging: 文字縮排 = left，首行 = left - hanging (即標記在 left-hanging)
            para.indent_left_pt = ind_left_pt
            if ind_hanging_pt > 0:
                para.indent_first_pt = -ind_hanging_pt
            elif ind_first_pt:
                para.indent_first_pt = ind_first_pt

        # 抽取 runs
        para.runs = extract_runs_from_p(p)
        paragraphs.append(para)

    return paragraphs


# ===========================================================================
# PDF 渲染
# ===========================================================================

def char_width(c: str, size: float) -> float:
    """估算單一字元寬度（半形 0.55，全形 1.0 倍字級）"""
    if c == "\t":
        return size * 2.0
    if ord(c) < 0x80:
        return size * 0.55
    return size * 1.0


@dataclass
class Atom:
    """版面上的最小單元（字元 + 樣式）"""
    char: str
    size: float
    bold: bool = False
    underline: bool = False
    is_break: bool = False  # 強制換行


def paragraph_to_atoms(para: Paragraph, default_size: float) -> list[Atom]:
    """將段落展開為 atom 列表（含 marker 文字）"""
    atoms: list[Atom] = []

    # marker
    if para.marker:
        # 將 marker 文字使用首個 run 的字級（若有）
        m_size = default_size
        if para.runs:
            first_real = next((r for r in para.runs if not r.is_break and r.text), None)
            if first_real and first_real.size:
                m_size = first_real.size
        for c in para.marker:
            atoms.append(Atom(char=c, size=m_size, bold=para.marker_bold))
        # marker 之後加一個空格分隔
        atoms.append(Atom(char=" ", size=m_size, bold=False))

    for run in para.runs:
        if run.is_break:
            atoms.append(Atom(char="", size=run.size or default_size,
                              is_break=True))
            continue
        size = run.size or default_size
        for c in run.text:
            atoms.append(Atom(char=c, size=size,
                              bold=run.bold, underline=run.underline))
    return atoms


def measure_line_width(line: list[Atom]) -> float:
    return sum(char_width(a.char, a.size) for a in line)


def wrap_atoms(atoms: list[Atom], max_width: float) -> list[list[Atom]]:
    """將 atoms 依寬度斷行；遇到 is_break 強制換行"""
    lines: list[list[Atom]] = []
    current: list[Atom] = []
    cur_w = 0.0
    for atom in atoms:
        if atom.is_break:
            lines.append(current)
            current = []
            cur_w = 0.0
            continue
        cw = char_width(atom.char, atom.size)
        if cur_w + cw > max_width and current:
            lines.append(current)
            current = [atom]
            cur_w = cw
        else:
            current.append(atom)
            cur_w += cw
    if current:
        lines.append(current)
    return lines if lines else [[]]


def render_paragraphs_to_pdf(
    paragraphs: list[Paragraph],
    out_pdf: Path,
    page_size: tuple[float, float] = (595, 842),   # A4 (points)
    margin: float = 56,                             # ~2cm
    default_size: float = 11,
    line_height_factor: float = 1.45,
):
    if not SYS_FONT_REGULAR.exists():
        raise FileNotFoundError(f"找不到中文字型：{SYS_FONT_REGULAR}")
    font_reg = SYS_FONT_REGULAR.read_bytes()
    font_bold = (
        SYS_FONT_BOLD.read_bytes() if SYS_FONT_BOLD.exists() else font_reg
    )

    doc = fitz.open()
    page_w, page_h = page_size

    page = doc.new_page(width=page_w, height=page_h)
    page.insert_font(fontname="cht-reg", fontbuffer=font_reg)
    page.insert_font(fontname="cht-bold", fontbuffer=font_bold)
    y = margin

    def new_page():
        nonlocal page, y
        page = doc.new_page(width=page_w, height=page_h)
        page.insert_font(fontname="cht-reg", fontbuffer=font_reg)
        page.insert_font(fontname="cht-bold", fontbuffer=font_bold)
        y = margin

    def draw_atoms(line_atoms: list[Atom], x_start: float, y_baseline: float):
        """依 atom 樣式逐字繪製，相鄰同樣式字串可一次寫入以節省指令"""
        x = x_start
        i = 0
        n = len(line_atoms)
        while i < n:
            a = line_atoms[i]
            # 合併相鄰相同樣式
            j = i + 1
            while j < n and line_atoms[j].bold == a.bold \
                    and line_atoms[j].underline == a.underline \
                    and line_atoms[j].size == a.size:
                j += 1
            segment = "".join(at.char for at in line_atoms[i:j])
            fontname = "cht-bold" if a.bold else "cht-reg"
            seg_w = sum(char_width(c, a.size) for c in segment)
            page.insert_text((x, y_baseline), segment,
                             fontname=fontname, fontsize=a.size)
            if a.underline:
                # 在 baseline 下方畫底線
                page.draw_line(
                    p1=(x, y_baseline + a.size * 0.08),
                    p2=(x + seg_w, y_baseline + a.size * 0.08),
                    color=(0, 0, 0), width=max(0.5, a.size * 0.05),
                )
            x += seg_w
            i = j

    for para in paragraphs:
        # 文字（後續行）的左邊距
        text_x = margin + max(0, para.indent_left_pt)
        # 首行 x：text_x + indent_first_pt（hanging 為負）
        first_x = text_x + para.indent_first_pt
        first_x = max(margin, first_x)

        # 計算可用寬度（不同行可能不同：首行 vs 後續行）
        max_w_first = page_w - margin - first_x
        max_w_cont = page_w - margin - text_x

        atoms = paragraph_to_atoms(para, default_size)

        if not atoms:
            # 空段：插一個小的垂直空白
            y += default_size * line_height_factor
            if y > page_h - margin:
                new_page()
            continue

        # 為了同時處理首行/後續行的不同寬度，先以較大的寬度斷一次，
        # 再依序判斷每行是否超出對應寬度。若首行容納不下則把多的塞到下行。
        # 採簡化策略：先取 marker（如果有的話）放第一行，後續用 text_x 寬度斷
        # 這裡採用通用做法：使用較小的寬度（max_w_cont）為準，準確但首行未拉滿
        # 更精準的做法：自行寫一個雙寬度貪婪斷行
        lines = wrap_atoms_two_widths(atoms, max_w_first, max_w_cont)

        # 取得段落中最大字級作為行高基準
        line_sizes = [
            max((a.size for a in line), default=default_size)
            for line in lines
        ]

        for idx, (line, line_size) in enumerate(zip(lines, line_sizes)):
            line_h = line_size * line_height_factor
            if y + line_h > page_h - margin:
                new_page()
            # x 起始
            if idx == 0:
                x_start = first_x
                avail = max_w_first
            else:
                x_start = text_x
                avail = max_w_cont

            # 對齊調整（置中/靠右只對「不含尾段空白」的內容生效）
            visible_w = measure_line_width(line)
            if para.align == "center":
                x_start = x_start + (avail - visible_w) / 2
            elif para.align == "right":
                x_start = x_start + (avail - visible_w)

            baseline = y + line_size
            draw_atoms(line, x_start, baseline)
            y += line_h

    # 子集化字型 → 縮小 PDF
    try:
        doc.subset_fonts(verbose=False)
    except Exception:
        pass

    doc.save(out_pdf, garbage=4, deflate=True, clean=True)
    doc.close()


def wrap_atoms_two_widths(atoms: list[Atom],
                          first_width: float,
                          cont_width: float) -> list[list[Atom]]:
    """支援首行寬度不同的貪婪斷行"""
    lines: list[list[Atom]] = []
    current: list[Atom] = []
    cur_w = 0.0
    max_w = first_width
    for atom in atoms:
        if atom.is_break:
            lines.append(current)
            current = []
            cur_w = 0.0
            max_w = cont_width
            continue
        cw = char_width(atom.char, atom.size)
        if cur_w + cw > max_w and current:
            lines.append(current)
            current = [atom]
            cur_w = cw
            max_w = cont_width
        else:
            current.append(atom)
            cur_w += cw
    if current:
        lines.append(current)
    if not lines:
        lines = [[]]
    return lines


def render_notice_pdf(out_pdf: Path, title: str, message: str,
                      page_size=(595, 842), margin=56):
    """產生說明 PDF（針對無法轉換之檔案）"""
    if not SYS_FONT_REGULAR.exists():
        raise FileNotFoundError(f"找不到中文字型：{SYS_FONT_REGULAR}")
    font_buf = SYS_FONT_REGULAR.read_bytes()
    doc = fitz.open()
    page_w, page_h = page_size
    page = doc.new_page(width=page_w, height=page_h)
    page.insert_font(fontname="cht-reg", fontbuffer=font_buf)

    y = margin
    page.insert_text((margin, y + 22), title, fontname="cht-reg", fontsize=22)
    y += 22 * 2.2

    # 簡單斷行
    content_w = page_w - 2 * margin
    for raw_line in message.split("\n"):
        if not raw_line:
            y += 18
            continue
        # 依字寬切
        current = ""
        cur_w = 0.0
        for ch in raw_line:
            cw = char_width(ch, 12)
            if cur_w + cw > content_w and current:
                page.insert_text((margin, y + 12), current,
                                 fontname="cht-reg", fontsize=12)
                y += 18
                current = ch
                cur_w = cw
            else:
                current += ch
                cur_w += cw
        if current:
            page.insert_text((margin, y + 12), current,
                             fontname="cht-reg", fontsize=12)
            y += 18

    try:
        doc.subset_fonts(verbose=False)
    except Exception:
        pass
    doc.save(out_pdf, garbage=4, deflate=True, clean=True)
    doc.close()


# ===========================================================================
# 主流程
# ===========================================================================

def convert_file(src: Path, dst: Path) -> tuple[bool, str]:
    fmt = detect_format(src)

    if fmt == "docx":
        try:
            paras = extract_paragraphs(src)
            render_paragraphs_to_pdf(paras, dst)
            return True, f"docx ({len(paras)} 段)"
        except Exception as e:
            return False, f"解析 docx 失敗: {e}"

    if fmt == "irm":
        msg = (
            f"原始檔名：{src.name}\n"
            f"\n"
            f"此檔案為 Microsoft Information Protection (IRM/RMS) 加密文件。\n"
            f"在沒有適當解密授權的情況下，任何工具（包含 Microsoft Word 本身）"
            f"都無法取得原始內容。\n"
            f"\n"
            f"如需取得內容，請：\n"
            f"  1. 確認您的 Microsoft 帳號已被授與此文件的檢視授權\n"
            f"  2. 使用授權的 Microsoft Word 開啟原始檔案\n"
            f"  3. 再以 Word 內建功能另存為 PDF\n"
            f"\n"
            f"檔案格式檢測：副檔名 {src.suffix}，"
            f"實際為 OLE 複合文件含 EncryptedPackage 流。"
        )
        render_notice_pdf(dst, "受 IRM 保護之文件 (無法自動轉換)", msg)
        return False, "IRM 加密，產生說明 PDF"

    if fmt == "doc":
        msg = (
            f"原始檔名：{src.name}\n"
            f"\n"
            f"此檔案為 Word 97-2003 二進位格式 (.doc)。\n"
            f"純 Python 環境（無 Microsoft Word）無法解析此格式的內容。\n"
            f"\n"
            f"建議轉換方式：\n"
            f"  1. 用 Microsoft Word 開啟此檔案\n"
            f"  2. 另存為 .docx 或直接匯出為 PDF\n"
            f"  3. 重新將 .docx 放入 source 資料夾後再執行本程式"
        )
        render_notice_pdf(dst, "舊版 .doc 格式 (需 Word 轉換)", msg)
        return False, "舊版 .doc，產生說明 PDF"

    return False, f"未知格式: {fmt}"


def main():
    SOURCE_DIR.mkdir(parents=True, exist_ok=True)
    RESULT_DIR.mkdir(parents=True, exist_ok=True)

    word_files = sorted(
        list(SOURCE_DIR.glob("*.docx")) + list(SOURCE_DIR.glob("*.doc"))
    )
    if not word_files:
        print(f"在 {SOURCE_DIR.resolve()} 中找不到 .docx 或 .doc 檔案")
        return

    fmt_counts: dict[str, int] = {}
    fmt_per_file: list[tuple[Path, str]] = []
    for f in word_files:
        fmt = detect_format(f)
        fmt_counts[fmt] = fmt_counts.get(fmt, 0) + 1
        fmt_per_file.append((f, fmt))

    print(f"找到 {len(word_files)} 個 Word 檔案\n")
    print("格式檢測：")
    if fmt_counts.get("docx"):
        print(f"  [可轉換]   標準 OOXML (.docx)        : {fmt_counts['docx']} 個")
    if fmt_counts.get("irm"):
        print(f"  [無法解密] IRM/RMS 加密文件          : {fmt_counts['irm']} 個（將產生說明 PDF）")
    if fmt_counts.get("doc"):
        print(f"  [需 Word]  舊版 Word 97-2003 (.doc)  : {fmt_counts['doc']} 個（將產生說明 PDF）")
    if fmt_counts.get("unknown"):
        print(f"  [未知]                                : {fmt_counts['unknown']} 個")
    print()

    real_success = notice_only = skip_count = 0
    failed: list[tuple[str, str]] = []

    for i, (src, _fmt) in enumerate(fmt_per_file, 1):
        dst = RESULT_DIR / (src.stem + ".pdf")
        if dst.exists():
            print(f"  [{i:>2}/{len(word_files)}] - {src.name}（已存在，跳過）")
            skip_count += 1
            continue
        print(f"  [{i:>2}/{len(word_files)}] {src.name} ...", end=" ", flush=True)
        try:
            ok, msg = convert_file(src, dst)
            if ok:
                print(f"OK {msg}")
                real_success += 1
            else:
                print(f"NOTICE {msg}")
                notice_only += 1
        except Exception as e:
            print(f"FAIL 例外: {e}")
            failed.append((src.name, str(e)))

    print()
    print("=" * 70)
    print(f"完成：實際轉換 {real_success}，僅產生說明 {notice_only}，"
          f"跳過 {skip_count}，失敗 {len(failed)}")
    if failed:
        print("\n失敗清單：")
        for name, err in failed:
            print(f"  - {name}: {err}")
    print(f"\n輸出目錄：{RESULT_DIR.resolve()}")


if __name__ == "__main__":
    main()
