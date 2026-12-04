# -*- coding: utf-8 -*-
import os
import io
import codecs
import copy
import shutil
import difflib
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from tkinterdnd2 import TkinterDnD, DND_FILES
from docx import Document
import docx
import docx.document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph as DocxParagraph
from docx.table import Table as DocxTable

import re
from PIL import Image
import customtkinter as ctk
import threading
import queue
import time
import traceback
import sys
import configparser # 用於讀寫設定檔

from app_languages import LANGUAGES

# --- TXT 編碼 ---
# 注意：GBK 幾乎能「成功」解碼所有 Big5 位元組（但結果是亂碼），latin-1 永遠不會失敗，
# 所以順序很重要：先 UTF-8，再依介面語言優先嘗試對應的在地編碼。
TXT_PREFERRED_ENCODINGS = {"zh-tw": ["cp950"], "ja": ["cp932"], "en": ["cp1252"]}
TXT_FALLBACK_ENCODINGS = ["cp950", "cp932", "gb18030", "cp1252"]
# 手動選擇用的編碼清單 (程式代碼, 顯示名稱)
ENCODING_CHOICES = [
    ("utf-8", "UTF-8"), ("utf-8-sig", "UTF-8 (BOM)"), ("utf-16", "UTF-16"),
    ("cp950", "Big5 (cp950)"), ("big5hkscs", "Big5-HKSCS"), ("gb18030", "GBK / GB18030"), ("cp932", "Shift-JIS (cp932)"),
    ("cp949", "EUC-KR (cp949)"), ("cp1252", "Western (cp1252)"), ("latin-1", "Latin-1"),
]
ENCODING_LABELS = dict(ENCODING_CHOICES)

def encoding_display_name(enc):
    return ENCODING_LABELS.get(enc, enc)

def _split_newlines(text):
    newline = "\r\n" if "\r\n" in text else "\n"
    return text.replace("\r\n", "\n").replace("\r", "\n"), newline

def decode_text_file(path, encoding):
    """以指定編碼嚴格解碼，失敗時拋出 UnicodeDecodeError。回傳 (內容, 換行符號)。"""
    with open(path, "rb") as f:
        raw = f.read()
    return _split_newlines(raw.decode(encoding))

def read_text_file(path, lang_code="zh-tw", known_encoding=None, default_encoding=None):
    """讀取 TXT，回傳 (內容, 編碼, 換行符號)。內容中的換行一律轉成 \\n。
    嘗試順序：此檔已確定的編碼 → BOM → 使用者設定的預設編碼 → UTF-8 → 依介面語言的在地編碼。"""
    with open(path, "rb") as f:
        raw = f.read()
    candidates = []
    if known_encoding:
        candidates.append(known_encoding)
    if raw.startswith(codecs.BOM_UTF8):
        candidates.append("utf-8-sig")
    elif raw.startswith(codecs.BOM_UTF16_LE) or raw.startswith(codecs.BOM_UTF16_BE):
        candidates.append("utf-16")
    if default_encoding and default_encoding != "auto":
        candidates.append(default_encoding)
    preferred = TXT_PREFERRED_ENCODINGS.get(lang_code, [])
    # 修正：無 BOM 的檔案用 "utf-8"，不能用 "utf-8-sig"，否則存檔時會被加上 BOM
    candidates += ["utf-8"] + preferred + TXT_FALLBACK_ENCODINGS
    seen = set()
    for enc in candidates:
        if enc in seen:
            continue
        seen.add(enc)
        try:
            text, newline = _split_newlines(raw.decode(enc))
            return text, enc, newline
        except (UnicodeDecodeError, LookupError):
            continue
    text, newline = _split_newlines(raw.decode("latin-1"))
    return text, "latin-1", newline

def apply_rules_to_text(text, rules, case_sensitive=True):
    for search_text, replace_text in rules:
        if not search_text:
            continue
        if case_sensitive:
            text = text.replace(search_text, replace_text)
        else:
            text = re.sub(re.escape(search_text), lambda m, r=replace_text: r, text, flags=re.IGNORECASE)
    return text

def find_matches(text, search, case_sensitive=True):
    """回傳不重疊的 (開始, 結束) 位置清單。"""
    if not search:
        return []
    if case_sensitive:
        result, i = [], text.find(search)
        while i != -1:
            result.append((i, i + len(search)))
            i = text.find(search, i + len(search))
        return result
    return [(m.start(), m.end()) for m in re.finditer(re.escape(search), text, re.IGNORECASE)]

# --- DOCX 底層：只動文字元素，圖片、欄位、分頁符號等其他內容一律保留 ---
_W_T, _W_TAB, _W_PTAB, _W_BR, _W_CR, _W_NBH, _W_RPR = (
    qn("w:t"), qn("w:tab"), qn("w:ptab"), qn("w:br"), qn("w:cr"), qn("w:noBreakHyphen"), qn("w:rPr"))
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_INVALID_XML_CHARS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")

def _is_text_child(el):
    tag = el.tag
    if tag in (_W_T, _W_TAB, _W_PTAB, _W_CR, _W_NBH):
        return True
    # 只有一般換行才算文字；分頁、分欄符號 (type=page/column) 必須保留
    return tag == _W_BR and el.get(qn("w:type")) in (None, "textWrapping")

def _child_text(el):
    tag = el.tag
    if tag == _W_T:
        return el.text or ""
    if tag in (_W_TAB, _W_PTAB):
        return "\t"
    if tag == _W_NBH:
        return "-"
    return "\n"

def run_text(r):
    return "".join(_child_text(c) for c in r if _is_text_child(c))

def _make_t(s):
    t = OxmlElement("w:t")
    t.text = s
    t.set(_XML_SPACE, "preserve")
    return t

def set_run_text(r, text):
    """只替換 run 中的文字元素。python-docx 內建的 run.text = ... 會連同圖片一起清掉。"""
    text = _INVALID_XML_CHARS.sub("", text)
    kids = [c for c in r if _is_text_child(c)]
    if kids:
        idx = r.index(kids[0])
    else:
        rpr = r.find(_W_RPR)
        idx = r.index(rpr) + 1 if rpr is not None else 0
    for c in kids:
        r.remove(c)
    new, buf = [], ""
    for ch in text:
        if ch in "\t\n":
            if buf:
                new.append(_make_t(buf))
                buf = ""
            new.append(OxmlElement("w:tab" if ch == "\t" else "w:br"))
        else:
            buf += ch
    if buf:
        new.append(_make_t(buf))
    for k, el in enumerate(new):
        r.insert(idx + k, el)

def para_runs(paragraph):
    """段落中所有 run（含超連結內的），依文件順序。"""
    return paragraph._p.xpath("./w:r | ./w:hyperlink/w:r")

def para_text(paragraph):
    return "".join(run_text(r) for r in para_runs(paragraph))

def paragraph_has_objects(paragraph):
    """段落內有圖片、物件或分節設定時，不可整段刪除。"""
    p = paragraph._p
    if p.xpath(".//w:drawing | .//w:pict | .//w:object"):
        return True
    ppr = p.pPr
    return ppr is not None and ppr.find(qn("w:sectPr")) is not None

# --- DOCX 結構走訪 ---
def iter_block_items(container):
    """依文件順序產生段落與表格（Document、表格儲存格、頁首頁尾皆可）。"""
    if isinstance(container, docx.document.Document):
        container = container._body
    for child in container._element.iterchildren():
        if child.tag == qn("w:p"):
            yield DocxParagraph(child, container)
        elif child.tag == qn("w:tbl"):
            yield DocxTable(child, container)

def iter_paragraphs(container):
    """依序產生所有段落，包含（巢狀）表格內的段落；合併儲存格只處理一次。"""
    for block in iter_block_items(container):
        if isinstance(block, DocxParagraph):
            yield block
        else:
            seen = set()
            for row in block.rows:
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    yield from iter_paragraphs(cell)

def iter_all_paragraphs(doc):
    """本文 + 表格 + 頁首頁尾的所有段落。"""
    yield from iter_paragraphs(doc)
    seen_parts = set()
    for section in doc.sections:
        for hf in (section.header, section.footer, section.first_page_header,
                   section.first_page_footer, section.even_page_header, section.even_page_footer):
            if hf.is_linked_to_previous:  # 連結到上一節的頁首尚未建立，存取會意外新建
                continue
            part = hf.part
            if part in seen_parts:
                continue
            seen_parts.add(part)
            yield from iter_paragraphs(hf)

def docx_to_text(doc):
    """編輯區顯示用的純文字（本文與表格，依文件順序，一段一行）。
    不可 strip：之後要用它和文件逐段比對。"""
    return "\n".join(para_text(p) for p in iter_paragraphs(doc))

def docx_search_text(doc):
    return "\n".join(para_text(p) for p in iter_all_paragraphs(doc))

# --- DOCX 取代與純文字回寫 ---
def replace_in_paragraph(paragraph, search, replace, case_sensitive=True):
    """在 run 層級取代文字，保留每個 run 的格式；可處理跨 run 的匹配。回傳取代次數。"""
    runs = para_runs(paragraph)
    texts = [run_text(r) for r in runs]
    full = "".join(texts)
    matches = find_matches(full, search, case_sensitive)
    if not matches:
        return 0
    bounds, pos = [], 0
    for t in texts:
        bounds.append((pos, pos + len(t)))
        pos += len(t)
    for s, e in reversed(matches):  # 從後往前處理，前面的位置不受影響
        first = next(k for k, (a, b) in enumerate(bounds) if a <= s < b)
        last = next(k for k, (a, b) in enumerate(bounds) if a < e <= b)
        a0 = bounds[first][0]
        if first == last:
            texts[first] = texts[first][:s - a0] + replace + texts[first][e - a0:]
        else:
            texts[first] = texts[first][:s - a0] + replace
            for k in range(first + 1, last):
                texts[k] = ""
            texts[last] = texts[last][e - bounds[last][0]:]
    for r, new_text in zip(runs, texts):
        if run_text(r) != new_text:
            set_run_text(r, new_text)
    return len(matches)

def replace_in_docx(doc, rules, case_sensitive=True):
    """對整份文件（含表格、頁首頁尾、超連結文字）依序套用規則，回傳總取代次數。"""
    total = 0
    for paragraph in iter_all_paragraphs(doc):
        for search_text, replace_text in rules:
            total += replace_in_paragraph(paragraph, search_text, replace_text, case_sensitive)
    return total

def apply_text_to_paragraph(paragraph, new_text):
    """以字元層級比對，把段落改成 new_text：沒變的字保留原本格式，新字沿用相鄰文字的格式。"""
    runs = para_runs(paragraph)
    texts = [run_text(r) for r in runs]
    old = "".join(texts)
    if old == new_text:
        return
    if not runs:
        r = OxmlElement("w:r")
        paragraph._p.append(r)
        set_run_text(r, new_text)
        return
    owner = []
    for k, t in enumerate(texts):
        owner.extend([k] * len(t))
    new_texts = [""] * len(runs)
    sm = difflib.SequenceMatcher(None, old, new_text, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i1, i2):
                new_texts[owner[k]] += old[k]
        elif tag in ("replace", "insert"):
            if tag == "replace":
                target = owner[i1]
            else:
                target = owner[i1 - 1] if i1 > 0 else (owner[0] if owner else 0)
            new_texts[target] += new_text[j1:j2]
    for r, t, nt in zip(runs, texts, new_texts):
        if t != nt:
            set_run_text(r, nt)

def _new_paragraph_like(paragraph, text):
    """建立與 paragraph 同樣段落格式、同樣字元格式的新段落（不複製分節設定）。"""
    new_p = OxmlElement("w:p")
    ppr = paragraph._p.pPr
    if ppr is not None:
        ppr_copy = copy.deepcopy(ppr)
        for s in ppr_copy.findall(qn("w:sectPr")):
            ppr_copy.remove(s)
        new_p.append(ppr_copy)
    r = OxmlElement("w:r")
    for old_r in para_runs(paragraph):
        rpr = old_r.find(_W_RPR)
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
            break
    new_p.append(r)
    set_run_text(r, text)
    return DocxParagraph(new_p, paragraph._parent)

def _delete_paragraph(paragraph):
    """刪除段落；若含圖片、分節設定，或是儲存格中唯一的段落，則只清空文字。"""
    p = paragraph._p
    parent = p.getparent()
    only_in_cell = parent.tag == qn("w:tc") and len(parent.findall(qn("w:p"))) <= 1
    if paragraph_has_objects(paragraph) or only_in_cell:
        apply_text_to_paragraph(paragraph, "")
    else:
        parent.remove(p)

def apply_text_to_docx(doc, new_text):
    """把編輯區的純文字寫回 Document，只修改有變動的段落與文字。
    取代舊做法（建立空白文件逐行寫入，會丟掉所有格式、圖片、表格、頁首頁尾）。"""
    paras = list(iter_paragraphs(doc))
    new_lines = new_text.split("\n")
    if not paras:
        for line in new_lines:
            doc.add_paragraph(line)
        return
    old_lines, owner, line_count = [], [], []
    for idx, p in enumerate(paras):
        lines = para_text(p).split("\n")
        old_lines.extend(lines)
        owner.extend([idx] * len(lines))
        line_count.append(len(lines))
    if old_lines == new_lines:
        return
    ops = difflib.SequenceMatcher(None, old_lines, new_lines, autojunk=False).get_opcodes()
    n_old = len(old_lines)
    # 1) 找出內容有變動的段落
    dirty = set()
    for tag, i1, i2, j1, j2 in ops:
        if tag in ("replace", "delete"):
            dirty.update(owner[i1:i2])
        elif tag == "insert" and 0 < i1 < n_old and owner[i1 - 1] == owner[i1]:
            dirty.add(owner[i1])  # 插在同一段落的兩行（段內換行）之間
    def map_old_to_new(k):
        """把未變動區域中的舊行號換算成新行號。"""
        if k >= n_old:
            return len(new_lines)
        for tag, i1, i2, j1, j2 in ops:
            if tag == "equal" and i1 <= k < i2:
                return j1 + (k - i1)
        raise ValueError("line mapping failed")
    first_line = {}
    for k, idx in enumerate(owner):
        first_line.setdefault(idx, k)
    actions = []
    # 2) 連續的變動段落合成一個區塊，對應到新文字的行範圍
    sorted_dirty = sorted(dirty)
    blocks, start = [], None
    for idx in sorted_dirty:
        if start is None:
            start = prev = idx
        elif idx == prev + 1:
            prev = idx
        else:
            blocks.append((start, prev))
            start = prev = idx
    if start is not None:
        blocks.append((start, prev))
    for pa, pb in blocks:
        a = first_line[pa]
        b = first_line[pb] + line_count[pb]
        new_a = 0 if a == 0 else map_old_to_new(a - 1) + 1
        new_b = map_old_to_new(b) if b < n_old else len(new_lines)
        actions.append(("block", pa, pb, new_lines[new_a:new_b]))
    # 3) 插在兩個未變動段落之間的新行 → 新段落
    for tag, i1, i2, j1, j2 in ops:
        if tag != "insert":
            continue
        before = owner[i1 - 1] if i1 > 0 else None
        after = owner[i1] if i1 < n_old else None
        if (before is not None and before in dirty) or (after is not None and after in dirty):
            continue
        if before is not None and before == after:
            continue
        actions.append(("insert", before, after, new_lines[j1:j2]))
    # 4) 套用（段落物件已先取得，修改順序不影響）
    for action in actions:
        if action[0] == "block":
            _, pa, pb, lines = action
            pos = 0
            last_kept = None
            for idx in range(pa, pb + 1):
                cnt = line_count[idx]
                if pos >= len(lines):
                    _delete_paragraph(paras[idx])
                    continue
                if idx == pb:
                    chunk = lines[pos:pos + cnt]
                else:
                    chunk = lines[pos:pos + cnt]
                apply_text_to_paragraph(paras[idx], "\n".join(chunk))
                pos += len(chunk)
                last_kept = paras[idx]
            anchor = last_kept or paras[pb]
            for line in lines[pos:]:
                new_para = _new_paragraph_like(anchor, line)
                anchor._p.addnext(new_para._p)
                anchor = new_para
        else:
            _, before, after, lines = action
            if before is not None:
                anchor = paras[before]
                for line in lines:
                    new_para = _new_paragraph_like(anchor, line)
                    anchor._p.addnext(new_para._p)
                    anchor = new_para
            else:
                ref = paras[after]
                for line in lines:
                    new_para = _new_paragraph_like(ref, line)
                    ref._p.addprevious(new_para._p)

def docx_to_bytes(doc):
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def copy_docx(doc):
    return Document(io.BytesIO(docx_to_bytes(doc)))


# --- 外觀設定 ---
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

# --- 字型定義 ---
BASE_FONT_SIZE = 14
APP_FONT = ("微軟正黑體", BASE_FONT_SIZE)
APP_FONT_BOLD = ("微軟正黑體", BASE_FONT_SIZE, "bold")
APP_FONT_LARGE_BOLD = ("微軟正黑體", BASE_FONT_SIZE + 2, "bold")
TOOLTIP_FONT = ("微軟正黑體", BASE_FONT_SIZE - 2)
# 依序嘗試的介面字型：英文／日文版 Windows 上「微軟正黑體」這個中文名稱可能找不到
UI_FONT_CANDIDATES = ["微軟正黑體", "Microsoft JhengHei UI", "Microsoft JhengHei", "Meiryo UI", "Meiryo",
                      "Yu Gothic UI", "Microsoft YaHei UI", "Segoe UI", "Noto Sans CJK TC", "Arial"]

def apply_ui_font(root):
    """建立視窗後，挑選系統中實際存在的字型，更新全域字型設定。"""
    global APP_FONT, APP_FONT_BOLD, APP_FONT_LARGE_BOLD, TOOLTIP_FONT
    try:
        from tkinter import font as tkfont
        families = set(tkfont.families(root))
    except Exception:
        return
    family = next((f for f in UI_FONT_CANDIDATES if f in families), None)
    if not family:
        return
    APP_FONT = (family, BASE_FONT_SIZE)
    APP_FONT_BOLD = (family, BASE_FONT_SIZE, "bold")
    APP_FONT_LARGE_BOLD = (family, BASE_FONT_SIZE + 2, "bold")
    TOOLTIP_FONT = (family, BASE_FONT_SIZE - 2)

# --- 圖示路徑定義 ---
# 根據是否為 PyInstaller 打包的程式，動態設定圖示基礎路徑
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    # 如果是 PyInstaller 打包的程式，使用臨時資料夾路徑
    # PyInstaller 會將 --add-data 添加的資源解壓縮到 sys._MEIPASS 下
    # 這裡的 "icons" 是你在打包命令中 --add-data "icons;icons" 的第二個參數（目標路徑）
    ICON_BASE_PATH = os.path.join(sys._MEIPASS, "icons")
else:
    # 修正：使用腳本所在目錄的絕對路徑，避免在其他目錄執行時找不到 icons
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    ICON_BASE_PATH = os.path.join(BASE_DIR, "icons")

# 確保所有圖示路徑使用這個 ICON_BASE_PATH
FOLDER_ICON_PATH = os.path.join(ICON_BASE_PATH, "folder_icon.png")
SEARCH_ICON_PATH = os.path.join(ICON_BASE_PATH, "search_icon.png")
UNDO_ICON_PATH = os.path.join(ICON_BASE_PATH, "undo_icon.png")
REDO_ICON_PATH = os.path.join(ICON_BASE_PATH, "redo_icon.png")
SAVE_ICON_PATH = os.path.join(ICON_BASE_PATH, "save_icon.png")
SAVE_ALL_ICON_PATH = os.path.join(ICON_BASE_PATH, "save_all_icon.png")
DELETE_ICON_PATH = os.path.join(ICON_BASE_PATH, "delete_icon.png")
BATCH_UNDO_ICON_PATH = os.path.join(ICON_BASE_PATH, "batch_undo_icon.png")
REFRESH_ICON_PATH = os.path.join(ICON_BASE_PATH, "refresh_icon.png")
HELP_ICON_PATH = os.path.join(ICON_BASE_PATH, "help_icon.png")
SETTINGS_ICON_PATH = os.path.join(ICON_BASE_PATH, "settings_icon.png")
MAGNIFY_ICON_PATH = os.path.join(ICON_BASE_PATH, "magnify_icon.png")
ADD_FILES_ICON_PATH = os.path.join(ICON_BASE_PATH, "add_files_icon.png") # 新增：匯入檔案圖示

# --- 圖示載入輔助函數 ---
def load_icon(icon_path, size):
    if os.path.exists(icon_path):
        try:
            icon_image = Image.open(icon_path)
            return ctk.CTkImage(light_image=icon_image, dark_image=icon_image, size=size)
        except Exception as e:
            print(f"警告：載入或處理圖示檔案失敗：{icon_path} - {e}")
            return None
    return None

# --- 其他全域常數 ---
BTN_ICON_SIZE = (int(BASE_FONT_SIZE * 1.8), int(BASE_FONT_SIZE * 1.8))
TREEVIEW_SCROLL_STEP = 10

# 設定檔路徑（使用程式所在目錄的絕對路徑）
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    # PyInstaller 打包後，使用 EXE 所在目錄
    _APP_DIR = os.path.dirname(sys.executable)
else:
    # 開發環境，使用腳本所在目錄
    _APP_DIR = os.path.dirname(os.path.abspath(__file__))
# 打包後的 EXE 常被裝在 Program Files（無寫入權限），因此 Windows 下改存到 %APPDATA%
if getattr(sys, 'frozen', False) and os.name == "nt" and os.environ.get("APPDATA"):
    _SETTINGS_DIR = os.path.join(os.environ["APPDATA"], "TextDocxBatchTool")
    try:
        os.makedirs(_SETTINGS_DIR, exist_ok=True)
    except OSError:
        _SETTINGS_DIR = _APP_DIR
else:
    _SETTINGS_DIR = _APP_DIR
SETTINGS_FILE_PATH = os.path.join(_SETTINGS_DIR, "app_settings.ini")

# --- 視窗置中輔助函數 ---
def center_window(window, width=None, height=None):
    """將視窗置中於螢幕。width/height 為「未縮放」的邏輯尺寸。
    修正：CTk 視窗的 geometry() 會自動乘上 Windows 縮放比例，原本計算位置時沒考慮，
    125%/150% 縮放下視窗會偏移，甚至比螢幕還大。"""
    window.update_idletasks()
    scale = 1.0
    get_scale = getattr(window, "_get_window_scaling", None)
    if callable(get_scale):
        try:
            scale = float(get_scale()) or 1.0
        except Exception:
            scale = 1.0
    if width is None:
        width = int(window.winfo_width() / scale)
    if height is None:
        height = int(window.winfo_height() / scale)
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    # 不超過螢幕（保留工作列空間）
    width = min(width, int(screen_width / scale) - 20)
    height = min(height, int((screen_height - 80) / scale))
    x = max(0, (screen_width - int(width * scale)) // 2)
    y = max(0, (screen_height - 80 - int(height * scale)) // 2)
    window.geometry(f"{width}x{height}+{x}+{y}")

# --- 自然排序輔助函數 ---
def natural_sort_key(s):
    return [int(text) if text.isdigit() else text.lower() for text in re.split('([0-9]+)', s)]

class DnDCTk(ctk.CTk, TkinterDnD.DnDWrapper):
    """customtkinter 主視窗 + 拖放支援。
    修正：原本用 TkinterDnD.Tk()（一般 tkinter 視窗）。Windows 縮放比例改變時，customtkinter 會先把
    視窗透明度設為 15%，再呼叫只有 CTk 視窗才有的方法；一般視窗沒有這個方法而出錯，透明度就卡在 15%。"""
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.TkdndVersion = TkinterDnD._require(self)

class Tooltip:
    def __init__(self, widget, text_key, delay=1000):
        self.widget = widget
        self.text_key = text_key
        self.delay = delay
        self.tooltip_window = None
        self.show_id = None

        self.widget.bind("<Enter>", self.schedule_show_tooltip, add="+")
        self.widget.bind("<Leave>", self.hide_tooltip, add="+")
        self.widget.bind("<ButtonPress>", self.hide_tooltip, add="+")

    def schedule_show_tooltip(self, event=None):
        self.hide_tooltip()

        app_instance = None
        current_widget = self.widget
        # 遍歷父元件以找到 WordEditorApp 實例 (通常是 root)
        while current_widget:
            if hasattr(current_widget, 'tr') and hasattr(current_widget, 'lang_code'):
                app_instance = current_widget
                break
            # 安全地獲取 master
            if hasattr(current_widget, 'master'):
                 current_master = getattr(current_widget, 'master')
                 if current_master is None: # 已達頂層
                     current_widget = None
                 else:
                     current_widget = current_master
            else: # 沒有 master 屬性
                 current_widget = None

        if app_instance and self.text_key:
            try:
                actual_text = app_instance.tr(self.text_key)
                if actual_text : # 確保 actual_text 不是 None 或空字串
                    self.show_id = self.widget.after(self.delay, lambda: self.show_tooltip_with_text(actual_text))
            except Exception as e:
                # 如果翻譯過程出錯，並且 text_key 本身是個可顯示的字串，就顯示 text_key
                # 這有助於在 app_languages.py 中缺少鍵時進行除錯
                if isinstance(self.text_key, str) and self.text_key :
                    self.show_id = self.widget.after(self.delay, lambda: self.show_tooltip_with_text(self.text_key))


    def show_tooltip_with_text(self, text_to_display):
        if self.tooltip_window or not text_to_display:
            return

        x = self.widget.winfo_rootx() + 20
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 5

        self.tooltip_window = tk.Toplevel(self.widget)
        self.tooltip_window.wm_overrideredirect(True)
        self.tooltip_window.wm_geometry(f"+{x}+{y}")

        label = tk.Label(self.tooltip_window, text=text_to_display, justify='left',
                         background="#FFFFE0", relief='solid', borderwidth=1,
                         font=TOOLTIP_FONT, wraplength=300)
        label.pack(ipadx=5, ipady=3)

    def hide_tooltip(self, event=None):
        if self.show_id:
            self.widget.after_cancel(self.show_id)
            self.show_id = None
        if self.tooltip_window:
            self.tooltip_window.destroy()
            self.tooltip_window = None

    def update_text_key(self, new_text_key):
        """當語言切換時，用來更新 Tooltip 的文字鍵名。"""
        self.text_key = new_text_key
        self.hide_tooltip() # 先隱藏當前的 Tooltip，下次滑鼠移入時會使用新的鍵名重新翻譯並顯示

class WordEditorApp:
    def __init__(self, root):
        self.root = root
        self.root.minsize(width=1050, height=650)
        
        # 主視窗置中
        center_window(self.root, 1200, 750)

        # 呼叫初始化函式來組織 __init__ 內容
        apply_ui_font(self.root)
        self._initialize_state()
        self._setup_styles_and_icons()
        self._setup_main_frames()
        self._setup_top_icon_buttons() # 頂部按鈕放在這裡
        self._setup_file_management_ui()
        self._setup_search_replace_ui()
        self._setup_center_editor_ui()
        self._setup_right_info_ui()
        self._bind_global_events()

        self.root.title(self.tr("app_title"))

        # 設定視窗圖示
        try:
            # 確保使用 PyInstaller 打包後的正確路徑
            # 修正：開發環境原本用相對路徑，從其他目錄執行會找不到
            icon_file_path = os.path.join(ICON_BASE_PATH, "app_icon.ico")

            if os.path.exists(icon_file_path):
                self.root.iconbitmap(icon_file_path)
            else:
                print(f"警告：視窗圖示檔案未找到：{icon_file_path}")
        except Exception as e:
            print(f"設定視窗圖示時發生錯誤：{e}")

        self.update_file_tree_display()
        self.update_word_count()
        # 確保在按鈕被建立後再設定其初始狀態
        if hasattr(self, 'btn_undo_batch'):
             self.btn_undo_batch.configure(state="disabled")
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.after(50, self._drain_ui_queue)
        self.on_tab_change() # Call this to set initial tab state and button states

    def _initialize_state(self):
        """初始化應用程式狀態相關的屬性。"""
        self.lang_code = "zh-tw" # 預設語言
        self.case_sensitive = True # 搜尋與取代是否區分大小寫
        self.backup_on_save = True # 覆蓋檔案前先複製成 .bak
        self.default_encoding = "auto" # TXT 預設讀取編碼
        self._load_settings() # 載入設定

        self.root.tr = self.tr # 讓根視窗也能存取翻譯函式，方便 Tooltip 使用
        self.root.lang_code = self.lang_code # 讓根視窗也能存取目前語言代碼

        self.files = []
        self.current_file = None
        self.current_file_type = None
        self.current_doc = None # 用於儲存目前開啟的 .docx Document 物件
        self.current_text_content = "" # 用於儲存目前檔案載入時的原始純文字內容
        self.search_results = {}
        self.modified_files = set() # 儲存已修改但未儲存的檔案路徑
        self.selected_files = {} # 儲存檔案列表中各檔案的勾選狀態 {file_path: True/False}
        self.modified_docs = {} # 儲存已修改的 .docx Document 物件 (用於格式化取代後、儲存前)
        self.modified_texts = {} # 儲存已修改的純文字內容 (用於txt，或docx純文字編輯後)
        self.file_timestamps = {} # 儲存檔案的最後修改時間戳記
        self.undo_stack = []
        self.redo_stack = []
        self.undo_limit = 100
        self._is_undoing_redoing = False # 標記是否正在執行復原/重做，避免觸發不必要的事件
        self.last_batch_originals = {} # 儲存上次批次取代前的原始檔案內容 (用於復原批次)
        self.text_editor_font_size = BASE_FONT_SIZE # 從 BASE_FONT_SIZE 初始化，這樣可以同步初始值
        self.sort_column = "filename" # 預設排序欄位
        self.sort_reverse = False # 預設排序方向 (False 為升冪)
        self._is_text_editor_enabled = False # 標記純文字編輯器是否可編輯
        self.file_info = {} # TXT 檔案的 {path: {"encoding":..., "newline":...}}，儲存時沿用原編碼
        self.replace_rules_data = {} # {treeview iid: (搜尋, 取代)}；不從 Treeview 讀回，避免 "007" 被轉成整數 7
        self._editor_refresh_job = None # 編輯區變更的延遲處理 (debounce)
        self._current_load_failed = False # 目前檔案載入失敗時，禁止編輯以免把錯誤訊息存回檔案
        self._batch_running = False
        # 背景執行緒不直接呼叫任何 Tk 函式（包括 root.after），只把工作放進佇列，由主執行緒定時取出執行。
        # 某些 Tcl/X11 組合下，從背景執行緒呼叫 Tk 會讓整個程式崩潰。
        self._ui_queue = queue.Queue()
        self.docx_text_dirty = set() # 編輯區文字比 modified_docs 中的 Document 新的 DOCX（存檔時需逐段寫回）

    def _load_settings(self):
        """從設定檔載入應用程式設定。"""
        try:
            config = configparser.ConfigParser()
            if os.path.exists(SETTINGS_FILE_PATH):
                config.read(SETTINGS_FILE_PATH, encoding='utf-8')
                if 'Settings' in config:
                    sec = config['Settings']
                    self.lang_code = sec.get('language', 'zh-tw')
                    self.case_sensitive = sec.getboolean('case_sensitive', fallback=True)
                    self.backup_on_save = sec.getboolean('backup_on_save', fallback=True)
                    enc = sec.get('default_encoding', 'auto')
                    self.default_encoding = enc if enc == 'auto' or enc in ENCODING_LABELS else 'auto' 
        except Exception as e:
            print(f"載入設定失敗: {e}")
        # 應用載入的語言
        self.root.tr = self.tr
        self.root.lang_code = self.lang_code

    def _save_settings(self):
        """將應用程式設定儲存到設定檔。"""
        try:
            config = configparser.ConfigParser()
            config['Settings'] = {
                'language': self.lang_code,
                'case_sensitive': str(self.case_sensitive),
                'backup_on_save': str(self.backup_on_save),
                'default_encoding': self.default_encoding,
            }
            with open(SETTINGS_FILE_PATH, 'w', encoding='utf-8') as configfile:
                config.write(configfile)
        except Exception as e:
            print(f"儲存設定失敗: {e}")

    def _setup_styles_and_icons(self):
        """設定 ttk 元件的樣式並載入所有圖示。"""
        # --- 檢查並建立圖示資料夾 ---
        if not os.path.exists(ICON_BASE_PATH):
            try:
                os.makedirs(ICON_BASE_PATH)
            except OSError as e:
                print(f"警告：無法建立圖示資料夾 {ICON_BASE_PATH} - {e}")

        # --- 載入所有圖示 ---
        self.folder_icon_img = load_icon(FOLDER_ICON_PATH, BTN_ICON_SIZE)
        self.search_icon_img = load_icon(SEARCH_ICON_PATH, BTN_ICON_SIZE)
        self.undo_icon_img = load_icon(UNDO_ICON_PATH, BTN_ICON_SIZE)
        self.redo_icon_img = load_icon(REDO_ICON_PATH, BTN_ICON_SIZE)
        self.save_icon_img = load_icon(SAVE_ICON_PATH, BTN_ICON_SIZE)
        self.save_all_icon_img = load_icon(SAVE_ALL_ICON_PATH, BTN_ICON_SIZE)
        self.delete_icon_img = load_icon(DELETE_ICON_PATH, BTN_ICON_SIZE)
        self.batch_undo_icon_img = load_icon(BATCH_UNDO_ICON_PATH, BTN_ICON_SIZE)
        self.refresh_icon_img = load_icon(REFRESH_ICON_PATH, BTN_ICON_SIZE)
        self.help_icon_img = load_icon(HELP_ICON_PATH, BTN_ICON_SIZE)
        self.settings_icon_img = load_icon(SETTINGS_ICON_PATH, BTN_ICON_SIZE)
        self.magnify_icon_img = load_icon(MAGNIFY_ICON_PATH, BTN_ICON_SIZE)
        self.add_files_icon_img = load_icon(ADD_FILES_ICON_PATH, BTN_ICON_SIZE) # 新增：匯入檔案圖示

        # --- 設定 ttk 元件的樣式 ---
        style = ttk.Style()
        style.configure("Treeview", font=APP_FONT, rowheight=int(BASE_FONT_SIZE * 2.0))
        style.configure("Treeview.Heading", font=APP_FONT_BOLD)
        style.configure("Vertical.TScrollbar", troughcolor=style.lookup("TFrame", "background"),
                        bordercolor=style.lookup("TFrame", "background"), arrowcolor=style.lookup("TFrame", "foreground"),
                        background=style.lookup("TFrame", "background"))
        style.configure("Horizontal.TScrollbar", troughcolor=style.lookup("TFrame", "background"),
                        bordercolor=style.lookup("TFrame", "background"), arrowcolor=style.lookup("TFrame", "foreground"),
                        background=style.lookup("TFrame", "background"))

        # 確保 Treeview 選擇的項目即使失去焦點也能保持藍色背景
        # CustomTkinter 的主題色可能會覆蓋，所以這裡嘗試更明確的設定
        style.map('Treeview',
            background=[('selected', '#3e84d4')], # 預設選擇時的背景色（藍色）
            foreground=[('selected', 'white')], # 選擇時的文字顏色
        )
        # 為了解決選取藍色框消失的問題，我們將在 on_file_tree_click 中手動應用tag
        style.configure("Custom.Treeview", font=APP_FONT, rowheight=int(BASE_FONT_SIZE * 2.0))
        style.map('Custom.Treeview',
            background=[('selected', '#3e84d4')],  # 預設選擇時的背景色（藍色）
            foreground=[('selected', 'white')],    # 選擇時的文字顏色
        )
        # 這裡不再需要 style.tag_configure，因為 tag_configure 是 Treeview 實例的方法


    def _setup_main_frames(self):
        """建立主視窗佈局框架。"""
        self.main_frame = ctk.CTkFrame(self.root, corner_radius=0, fg_color="transparent")
        self.main_frame.pack(padx=10, pady=10, fill="both", expand=True)

        self.main_frame.grid_rowconfigure(0, weight=1)
        self.main_frame.grid_columnconfigure(0, weight=0)
        self.main_frame.grid_columnconfigure(1, weight=1)
        self.main_frame.grid_columnconfigure(2, weight=0)

        self.left_frame = ctk.CTkFrame(self.main_frame, width=420, corner_radius=8)
        self.left_frame.grid(row=0, column=0, sticky="ns", padx=(0,5), pady=5)
        self.left_frame.grid_propagate(False)
        self.left_frame.grid_rowconfigure(0, weight=2)
        self.left_frame.grid_rowconfigure(1, weight=3)
        self.left_frame.grid_columnconfigure(0, weight=1)

        self.center_frame = ctk.CTkFrame(self.main_frame, corner_radius=8)
        self.center_frame.grid(row=0, column=1, sticky="nsew", padx=5, pady=5)
        # Center frame now has 2 rows for content + font slider row
        self.center_frame.grid_rowconfigure(0, weight=0) # Header
        self.center_frame.grid_rowconfigure(1, weight=1) # Tabview
        self.center_frame.grid_rowconfigure(2, weight=0) # Font slider
        self.center_frame.grid_columnconfigure(0, weight=1)

        self.right_frame = ctk.CTkFrame(self.main_frame, width=380, corner_radius=8)
        self.right_frame.grid(row=0, column=2, sticky="ns", padx=(5,0), pady=5)
        self.right_frame.grid_propagate(False)
        self.right_frame.grid_rowconfigure(1, weight=1)
        self.right_frame.grid_rowconfigure(3, weight=1)
        self.right_frame.grid_columnconfigure(0, weight=1)

    def _setup_top_icon_buttons(self):
        """設定頂部圖示按鈕 (設定與幫助)。"""
        self.top_icon_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        # 修正：main_frame 先 pack 且 expand，這個框架原本會被排到視窗底部
        self.top_icon_frame.pack(side="top", anchor="ne", fill="x", padx=8, pady=2, before=self.main_frame)
        self.top_icon_frame.grid_columnconfigure(0, weight=1)
        self.top_icon_frame.grid_columnconfigure(1, weight=0)
        self.top_icon_frame.grid_columnconfigure(2, weight=0)

        self.app_settings_button = ctk.CTkButton(
            self.top_icon_frame,
            image=self.settings_icon_img,
            text="",
            width=BTN_ICON_SIZE[0],
            height=BTN_ICON_SIZE[1],
            command=self.open_settings_dialog
        )
        self.app_settings_button.grid(row=0, column=1, sticky="e", padx=(2, 2))
        self.tooltip_app_settings_button = Tooltip(self.app_settings_button, "settings_tooltip")

        self.app_help_button = ctk.CTkButton(
            self.top_icon_frame,
            image=self.help_icon_img,
            text="",
            width=BTN_ICON_SIZE[0],
            height=BTN_ICON_SIZE[1],
            command=self.open_help_dialog
        )
        self.app_help_button.grid(row=0, column=2, sticky="e", padx=(2, 0))
        self.tooltip_app_help_button = Tooltip(self.app_help_button, "help_tooltip")

    def _setup_file_management_ui(self):
        """設定左側的檔案管理界面。"""
        self.file_management_frame = ctk.CTkFrame(self.left_frame, fg_color="transparent")
        self.file_management_frame.grid(row=0, column=0, sticky="nsew", padx=5, pady=(5,0))
        self.file_management_frame.grid_columnconfigure(0, weight=1)
        self.file_management_frame.grid_rowconfigure(3, weight=1)

        self.frame_files = ctk.CTkFrame(self.file_management_frame, fg_color="transparent")
        self.label_folder = ctk.CTkLabel(self.frame_files, text=self.tr("folder_section_label"), font=APP_FONT)
        self.label_folder.pack(side="left", padx=(0,2), anchor="w")
        self.entry_folder = ctk.CTkEntry(self.frame_files, font=APP_FONT)
        self.entry_folder.pack(side="left", padx=2, fill="x", expand=True, anchor="center")

        if self.folder_icon_img:
            self.btn_browse = ctk.CTkButton(self.frame_files, image=self.folder_icon_img, text="", command=self.load_folder, width=BTN_ICON_SIZE[0], height=BTN_ICON_SIZE[1])
        else:
            self.btn_browse = ctk.CTkButton(self.frame_files, text=self.tr("browse_folder_button_text_no_icon"), command=self.load_folder, font=APP_FONT, width=int(BASE_FONT_SIZE*3.5))
        self.btn_browse.pack(side="left", padx=(2,0), anchor="e")
        self.tooltip_btn_browse = Tooltip(self.btn_browse, "browse_folder_tooltip")

        # 新增匯入檔案按鈕
        if self.add_files_icon_img:
            self.btn_add_files = ctk.CTkButton(self.frame_files, image=self.add_files_icon_img, text="", command=self.add_files, width=BTN_ICON_SIZE[0], height=BTN_ICON_SIZE[1])
        else:
            self.btn_add_files = ctk.CTkButton(self.frame_files, text=self.tr("add_files_button_text_no_icon"), command=self.add_files, font=APP_FONT, width=int(BASE_FONT_SIZE*4))
        self.btn_add_files.pack(side="left", padx=(2,0), anchor="e") # 放在瀏覽按鈕旁邊
        self.tooltip_btn_add_files = Tooltip(self.btn_add_files, "add_files_tooltip")

        self.frame_files.pack(fill="x", pady=(0,5)) # 這行確保 frame_files 被pack

        file_list_header_frame = ctk.CTkFrame(self.file_management_frame, fg_color="transparent")
        file_list_header_frame.pack(fill="x", pady=(2,2))
        self.label_files = ctk.CTkLabel(file_list_header_frame, text=self.tr("loaded_files_label"), font=APP_FONT_BOLD)
        self.label_files.pack(side="left", anchor="w")

        sort_button_frame = ctk.CTkFrame(file_list_header_frame, fg_color="transparent")
        sort_button_frame.pack(side="right", anchor="e")
        self.btn_sort_name = ctk.CTkButton(sort_button_frame, text=self.tr("sort_name_button"), command=lambda: self.sort_files("filename"), font=APP_FONT, width=50, height=int(BASE_FONT_SIZE*1.8))
        self.btn_sort_name.pack(side="left", padx=1)
        self.tooltip_btn_sort_name = Tooltip(self.btn_sort_name, "sort_name_tooltip")
        self.btn_sort_date = ctk.CTkButton(sort_button_frame, text=self.tr("sort_date_button"), command=lambda: self.sort_files("date"), font=APP_FONT, width=50, height=int(BASE_FONT_SIZE*1.8))
        self.btn_sort_date.pack(side="left", padx=1)
        self.tooltip_btn_sort_date = Tooltip(self.btn_sort_date, "sort_date_tooltip")

        checkbox_control_frame = ctk.CTkFrame(self.file_management_frame, fg_color="transparent")
        checkbox_control_frame.pack(fill="x", pady=(0,2))
        self.select_all_var = tk.BooleanVar(value=False)
        self.select_all_check = ctk.CTkCheckBox(checkbox_control_frame, text=self.tr("select_all_checkbox"), variable=self.select_all_var, command=self.toggle_select_all, font=APP_FONT)
        self.select_all_check.pack(side="left", padx=5)
        self.tooltip_select_all_check = Tooltip(self.select_all_check, "select_all_tooltip")

        if self.delete_icon_img:
             self.btn_delete_selected = ctk.CTkButton(checkbox_control_frame, image=self.delete_icon_img, text="", command=self.delete_selected_files, width=BTN_ICON_SIZE[0]+2, height=BTN_ICON_SIZE[1]+2)
        else:
             self.btn_delete_selected = ctk.CTkButton(checkbox_control_frame, text=self.tr("remove_selected_button_text_no_icon"), command=self.delete_selected_files, font=APP_FONT, width=70)
        self.btn_delete_selected.pack(side="right", padx=5)
        self.tooltip_btn_delete_selected = Tooltip(self.btn_delete_selected, "remove_selected_tooltip")

        file_tree_frame = ctk.CTkFrame(self.file_management_frame, fg_color="transparent")
        file_tree_frame.pack(fill="both", expand=True, pady=0)

        # 使用自定義樣式來解決藍色框問題
        self.file_tree = ttk.Treeview(file_tree_frame, columns=("checkbox", "filename"), show="headings", height=7, style="Custom.Treeview")
        self.file_tree.heading("checkbox", text=self.tr("file_tree_col_checkbox"), anchor="center")
        self.file_tree.heading("filename", text=self.tr("file_tree_col_filename"), anchor="w")
        self.file_tree.column("checkbox", width=35, minwidth=35, stretch=tk.NO, anchor="center")
        self.file_tree.column("filename", width=1000, minwidth=350, stretch=tk.NO, anchor="w")
        self.file_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll_ft = ttk.Scrollbar(file_tree_frame, orient="vertical", command=self.file_tree.yview)
        v_scroll_ft.grid(row=0, column=1, sticky="ns")
        self.file_tree.configure(yscrollcommand=v_scroll_ft.set)
        h_scroll_ft = ttk.Scrollbar(file_tree_frame, orient="horizontal", command=self.file_tree.xview)
        h_scroll_ft.grid(row=1, column=0, sticky="ew")
        self.file_tree.configure(xscrollcommand=h_scroll_ft.set)
        file_tree_frame.columnconfigure(0, weight=1)
        file_tree_frame.rowconfigure(0, weight=1)
        self.file_tree.bind('<ButtonRelease-1>', self.on_file_tree_click)
        self.file_tree.bind('<Shift-MouseWheel>', self._on_shift_mouse_wheel_file_tree)
        self.file_tree.tag_configure("red", foreground="red")
        self.file_tree.tag_configure("black", foreground="black")
        self.file_tree.tag_configure("green", foreground="green") # 新增標籤用於搜尋結果
        self.file_tree.tag_configure("blue", foreground="blue") # 新增標籤用於搜尋結果
        # 將 tag_configure 移到 self.file_tree 建立之後
        self.file_tree.tag_configure("selected_item_tag", background="#3e84d4", foreground="white") # 新增用於選中項目標籤

    def _setup_search_replace_ui(self):
        """設定左側的搜尋/取代界面。"""
        self.search_replace_frame = ctk.CTkFrame(self.left_frame, fg_color="transparent")
        self.search_replace_frame.grid(row=1, column=0, sticky="nsew", padx=5, pady=0)
        self.search_replace_frame.grid_columnconfigure(0, weight=1)
        self.search_replace_frame.grid_rowconfigure(3, weight=1)

        self.label_search_replace_title = ctk.CTkLabel(self.search_replace_frame, text=self.tr("search_replace_title_label"), font=APP_FONT_BOLD)
        self.label_search_replace_title.pack(anchor="w", pady=(5,0), padx=5)
        options_frame = ctk.CTkFrame(self.search_replace_frame, fg_color="transparent")
        options_frame.pack(fill="x", pady=(2,2), padx=5)
        self.auto_save_var = tk.BooleanVar(value=False)
        self.auto_save_check = ctk.CTkCheckBox(options_frame, text=self.tr("auto_save_checkbox"), variable=self.auto_save_var, font=APP_FONT)
        self.auto_save_check.grid(row=0, column=0, sticky="w", padx=(0, 10), pady=1)
        self.tooltip_auto_save_check = Tooltip(self.auto_save_check, "auto_save_tooltip")
        self.backup_var = tk.BooleanVar(value=self.backup_on_save)
        self.backup_check = ctk.CTkCheckBox(options_frame, text=self.tr("backup_on_save_checkbox"), variable=self.backup_var,
                                            command=self._on_backup_toggle, font=APP_FONT)
        self.backup_check.grid(row=0, column=1, sticky="w", pady=1)
        self.tooltip_backup_check = Tooltip(self.backup_check, "backup_on_save_tooltip")
        self.case_sensitive_var = tk.BooleanVar(value=self.case_sensitive)
        self.case_sensitive_check = ctk.CTkCheckBox(options_frame, text=self.tr("case_sensitive_checkbox"), variable=self.case_sensitive_var,
                                                    command=self._on_case_sensitive_toggle, font=APP_FONT)
        self.case_sensitive_check.grid(row=1, column=0, sticky="w", padx=(0, 10), pady=1)
        self.tooltip_case_sensitive_check = Tooltip(self.case_sensitive_check, "case_sensitive_tooltip")

        input_fields_main_frame = ctk.CTkFrame(self.search_replace_frame, fg_color="transparent")
        input_fields_main_frame.pack(fill="x", padx=5)
        search_field_frame = ctk.CTkFrame(input_fields_main_frame, fg_color="transparent")
        search_field_frame.pack(fill="x", pady=1)
        self.label_search_input = ctk.CTkLabel(search_field_frame, text=self.tr("search_input_label"), font=APP_FONT)
        self.label_search_input.pack(side="left", padx=(0,2))
        self.entry_search = ctk.CTkEntry(search_field_frame, font=APP_FONT)
        self.entry_search.pack(side="left", fill="x", expand=True)
        self.tooltip_entry_search = Tooltip(self.entry_search, "search_input_tooltip")

        replace_field_frame = ctk.CTkFrame(input_fields_main_frame, fg_color="transparent")
        replace_field_frame.pack(fill="x", pady=1)
        self.label_replace_input = ctk.CTkLabel(replace_field_frame, text=self.tr("replace_input_label"), font=APP_FONT)
        self.label_replace_input.pack(side="left", padx=(0,2))
        self.entry_replace = ctk.CTkEntry(replace_field_frame, font=APP_FONT)
        self.entry_replace.pack(side="left", fill="x", expand=True)
        self.tooltip_entry_replace = Tooltip(self.entry_replace, "replace_input_tooltip")

        self.replace_rules_label = ctk.CTkLabel(self.search_replace_frame, text=self.tr("replace_rules_list_label"), font=APP_FONT)
        self.replace_rules_label.pack(anchor="w", pady=(2,0), padx=5)
        replace_tree_container = ctk.CTkFrame(self.search_replace_frame, fg_color="transparent")
        replace_tree_container.pack(fill="both", expand=True, pady=(2,5), padx=5)

        self.replace_tree = ttk.Treeview(replace_tree_container, columns=("search", "replace"), show="headings", height=5)
        self.replace_tree.heading("search", text=self.tr("replace_tree_col_search"))
        self.replace_tree.heading("replace", text=self.tr("replace_tree_col_replace"))
        self.replace_tree.column("search", width=200, minwidth=100, stretch=tk.NO, anchor="w")
        self.replace_tree.column("replace", width=200, minwidth=100, stretch=tk.NO, anchor="w")
        self.replace_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll_rt = ttk.Scrollbar(replace_tree_container, orient="vertical", command=self.replace_tree.yview)
        v_scroll_rt.grid(row=0, column=1, sticky="ns")
        self.replace_tree.configure(yscrollcommand=v_scroll_rt.set)
        h_scroll_rt = ttk.Scrollbar(replace_tree_container, orient="horizontal", command=self.replace_tree.xview)
        h_scroll_rt.grid(row=1, column=0, sticky="ew")
        self.replace_tree.configure(xscrollcommand=h_scroll_rt.set)
        replace_tree_container.grid_rowconfigure(0, weight=1)
        replace_tree_container.grid_columnconfigure(0, weight=1)
        self.replace_tree.bind('<Shift-MouseWheel>', self._on_shift_mouse_wheel_replace_tree)

        sr_btn_frame = ctk.CTkFrame(self.search_replace_frame, fg_color="transparent")
        sr_btn_frame.pack(fill="x", pady=(2,5), padx=5)

        self.btn_add_rule = ctk.CTkButton(sr_btn_frame, text=self.tr("add_rule_button"), command=self.add_replace_rule, font=APP_FONT)
        self.btn_add_rule.pack(side="left", padx=2, fill="x", expand=True)
        self.tooltip_btn_add_rule = Tooltip(self.btn_add_rule, "add_rule_tooltip")
        self.btn_remove_rule = ctk.CTkButton(sr_btn_frame, text=self.tr("remove_rule_button"), command=self.remove_replace_rule, font=APP_FONT)
        self.btn_remove_rule.pack(side="left", padx=2, fill="x", expand=True)
        self.tooltip_btn_remove_rule = Tooltip(self.btn_remove_rule, "remove_rule_tooltip")

        search_btn_actual_width = BTN_ICON_SIZE[0]+2 if self.search_icon_img else 50
        if self.search_icon_img:
            self.btn_search = ctk.CTkButton(sr_btn_frame, image=self.search_icon_img, text="", command=self.search_text, width=search_btn_actual_width, height=BTN_ICON_SIZE[1]+2)
        else:
            self.btn_search = ctk.CTkButton(sr_btn_frame, text=self.tr("search_button_text_no_icon"), command=self.search_text, font=APP_FONT, width=search_btn_actual_width)
        self.btn_search.pack(side="left", padx=2)
        self.tooltip_btn_search = Tooltip(self.btn_search, "search_button_tooltip")

        sr_btn_frame_2 = ctk.CTkFrame(self.search_replace_frame, fg_color="transparent")
        sr_btn_frame_2.pack(fill="x", pady=(0,5), padx=5)

        self.btn_replace_text_edit = ctk.CTkButton(sr_btn_frame_2, text=self.tr("plain_text_batch_button"), command=lambda: self.execute_replace_action("plain_text_batch"), font=APP_FONT)
        self.btn_replace_text_edit.pack(side="left", padx=2, fill="x", expand=True)
        self.tooltip_btn_replace_text_edit = Tooltip(self.btn_replace_text_edit, "plain_text_batch_tooltip")

        self.btn_replace_formatted = ctk.CTkButton(sr_btn_frame_2, text=self.tr("formatted_batch_button"), command=lambda: self.execute_replace_action("formatted_batch"), font=APP_FONT)
        self.btn_replace_formatted.pack(side="left", padx=2, fill="x", expand=True)
        self.tooltip_btn_replace_formatted = Tooltip(self.btn_replace_formatted, "formatted_batch_tooltip")

        undo_batch_actual_width = BTN_ICON_SIZE[0]+2 if self.batch_undo_icon_img else 70
        if self.batch_undo_icon_img:
            self.btn_undo_batch = ctk.CTkButton(sr_btn_frame_2, image=self.batch_undo_icon_img, text="", command=self.undo_last_batch_replace, width=undo_batch_actual_width, height=BTN_ICON_SIZE[1]+2, state="disabled")
        else:
            self.btn_undo_batch = ctk.CTkButton(sr_btn_frame_2, text=self.tr("undo_batch_button_text_no_icon"), command=self.undo_last_batch_replace, font=APP_FONT, width=undo_batch_actual_width, state="disabled")
        self.btn_undo_batch.pack(side="left", padx=2)
        self.tooltip_btn_undo_batch = Tooltip(self.btn_undo_batch, "undo_batch_tooltip")

    def _setup_center_editor_ui(self):
        """設定中間的編輯器和字體大小控制。"""
        header_frame_center = ctk.CTkFrame(self.center_frame, fg_color="transparent")
        header_frame_center.grid(row=0, column=0, sticky="ew", pady=(5,2), padx=5)
        header_frame_center.grid_columnconfigure(0, weight=1)
        header_frame_center.grid_columnconfigure(1, weight=0)
        header_frame_center.grid_columnconfigure(2, weight=0)
        header_frame_center.grid_columnconfigure(3, weight=0)

        self.label_current_file = ctk.CTkLabel(header_frame_center, text=f"{self.tr('current_file_label_prefix')} {self.tr('current_file_label_not_loaded')}",  font=APP_FONT_LARGE_BOLD, anchor="w")
        self.label_current_file.grid(row=0, column=0, sticky="ew", padx=(0,5))

        self.label_word_count = ctk.CTkLabel(header_frame_center, text=f"{self.tr('word_count_label_prefix')} {self.tr('word_count_label_none')}", font=APP_FONT, anchor="e")
        self.label_word_count.grid(row=0, column=1, sticky="e", padx=(5,5))

        refresh_btn_actual_width = BTN_ICON_SIZE[0]+2 if self.refresh_icon_img else int(BASE_FONT_SIZE*3.5)
        if self.refresh_icon_img:
            self.btn_refresh_current = ctk.CTkButton(header_frame_center, image=self.refresh_icon_img, text="", command=self.reload_current_file_from_disk, width=refresh_btn_actual_width, height=BTN_ICON_SIZE[1]+2)
        else:
            self.btn_refresh_current = ctk.CTkButton(header_frame_center, text=self.tr("refresh_current_button_text_no_icon"), command=self.reload_current_file_from_disk, font=APP_FONT, width=refresh_btn_actual_width)
        self.btn_refresh_current.grid(row=0, column=2, sticky="e", padx=(0,5))
        self.tooltip_btn_refresh_current = Tooltip(self.btn_refresh_current, "refresh_current_tooltip")

        button_row_frame_center = ctk.CTkFrame(header_frame_center, fg_color="transparent")
        button_row_frame_center.grid(row=0, column=3, sticky="e")
        btn_op_width = BTN_ICON_SIZE[0]+2 if self.undo_icon_img else int(BASE_FONT_SIZE*3.5)

        if self.undo_icon_img:
             self.btn_undo = ctk.CTkButton(button_row_frame_center, image=self.undo_icon_img, text="", command=self.undo, width=btn_op_width, height=BTN_ICON_SIZE[1]+2)
        else:
             self.btn_undo = ctk.CTkButton(button_row_frame_center, text=self.tr("undo_button_text_no_icon"), command=self.undo, font=APP_FONT, width=btn_op_width)
        self.btn_undo.pack(side="left", padx=(0,2))
        self.tooltip_btn_undo = Tooltip(self.btn_undo, "undo_tooltip")

        if self.redo_icon_img:
             self.btn_redo = ctk.CTkButton(button_row_frame_center, image=self.redo_icon_img, text="", command=self.redo, width=btn_op_width, height=BTN_ICON_SIZE[1]+2)
        else:
             self.btn_redo = ctk.CTkButton(button_row_frame_center, text=self.tr("redo_button_text_no_icon"), command=self.redo, font=APP_FONT, width=btn_op_width)
        self.btn_redo.pack(side="left", padx=2)
        self.tooltip_btn_redo = Tooltip(self.btn_redo, "redo_tooltip")

        if self.save_icon_img:
             self.btn_save_current = ctk.CTkButton(button_row_frame_center, image=self.save_icon_img, text="", command=self.save_file, width=btn_op_width, height=BTN_ICON_SIZE[1]+2)
        else:
             self.btn_save_current = ctk.CTkButton(button_row_frame_center, text=self.tr("save_current_button_text_no_icon"), command=self.save_file, font=APP_FONT, width=btn_op_width)
        self.btn_save_current.pack(side="left", padx=2)
        self.tooltip_btn_save_current = Tooltip(self.btn_save_current, "save_current_tooltip")

        if self.save_all_icon_img:
             self.btn_save_all = ctk.CTkButton(button_row_frame_center, image=self.save_all_icon_img, text="", command=self.save_all_selected_files, width=btn_op_width, height=BTN_ICON_SIZE[1]+2)
        else:
             self.btn_save_all = ctk.CTkButton(button_row_frame_center, text=self.tr("save_all_button_text_no_icon"), command=self.save_all_selected_files, font=APP_FONT, width=btn_op_width)
        self.btn_save_all.pack(side="left", padx=(2,0))
        self.tooltip_btn_save_all = Tooltip(self.btn_save_all, "save_all_tooltip")

        # --- Tabview (initialized in _create_tab_view method) ---
        self.tab_view = None
        self.text_content = None
        self.formatted_replace_content_frame = None
        self.label_formatted_replace_info = None
        self.formatted_preview_text = None
        self._create_tab_view() # Call a separate method to create tabview and its contents

        # --- Font Size Control Frame ---
        self.font_control_frame = ctk.CTkFrame(self.center_frame, fg_color="transparent")
        self.font_control_frame.grid(row=2, column=0, sticky="ew", padx=10, pady=(0, 10))
        self.font_control_frame.grid_columnconfigure(1, weight=1)

        if self.magnify_icon_img:
            self.magnify_label = ctk.CTkLabel(self.font_control_frame, text="", image=self.magnify_icon_img)
            self.magnify_label.grid(row=0, column=0, padx=(0,5))
        else:
            self.magnify_label = ctk.CTkLabel(self.font_control_frame, text="Aa", font=APP_FONT_BOLD)
            self.magnify_label.grid(row=0, column=0, padx=(0,5))

        self.font_size_slider = ctk.CTkSlider(self.font_control_frame, from_=8, to=72, number_of_steps=64, command=self.update_font_size_from_slider)
        self.font_size_slider.set(self.text_editor_font_size) # Set initial position based on current font size
        self.font_size_slider.grid(row=0, column=1, sticky="ew", padx=(0,5))

        # 將 label_font_size 改為 CTkEntry
        self.font_size_entry_var = tk.StringVar(value=str(self.text_editor_font_size))
        self.font_size_entry = ctk.CTkEntry(
            self.font_control_frame,
            textvariable=self.font_size_entry_var,
            width=50,
            font=APP_FONT,
            justify='center' # 讓文字置中
        )
        self.font_size_entry.grid(row=0, column=2, padx=(5,0))
        self.font_size_entry.bind('<Return>', self._on_font_size_entry_change)
        self.font_size_entry.bind('<FocusOut>', self._on_font_size_entry_change)

        # TXT 編碼選單：可用其他編碼重新讀取（修正亂碼），或存檔時轉換編碼
        self.label_encoding = ctk.CTkLabel(self.font_control_frame, text=self.tr("encoding_label"), font=APP_FONT)
        self.label_encoding.grid(row=0, column=3, padx=(15, 2))
        self.encoding_menu_var = tk.StringVar(value="—")
        self.encoding_menu = ctk.CTkOptionMenu(self.font_control_frame, values=[lbl for _, lbl in ENCODING_CHOICES],
                                               variable=self.encoding_menu_var, command=self._on_encoding_selected,
                                               width=150, font=APP_FONT, dropdown_font=APP_FONT, state="disabled")
        self.encoding_menu.grid(row=0, column=4)
        self.tooltip_encoding_menu = Tooltip(self.encoding_menu, "encoding_tooltip")


    def _setup_right_info_ui(self):
        """設定右側的搜尋結果和訊息列表。"""
        self.label_results = ctk.CTkLabel(self.right_frame, text=self.tr("search_results_label"), font=APP_FONT_BOLD)
        self.label_results.grid(row=0, column=0, sticky="ew", pady=(5,0), padx=5)
        tree_frame_right = ctk.CTkFrame(self.right_frame, fg_color="transparent")
        tree_frame_right.grid(row=1, column=0, sticky="nsew", pady=(0,2), padx=5)
        tree_frame_right.grid_columnconfigure(0, weight=1)
        tree_frame_right.grid_rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(tree_frame_right, columns=("filename", "count"), show="headings", height=10)
        self.tree.heading("filename", text=self.tr("search_tree_col_filename"))
        self.tree.heading("count", text=self.tr("search_tree_col_count"))
        self.tree.column("filename", width=1000, minwidth=250, stretch=tk.NO, anchor="w")
        self.tree.column("count", width=60, minwidth=40, stretch=tk.NO, anchor="center")
        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll_results = ttk.Scrollbar(tree_frame_right, orient="vertical", command=self.tree.yview)
        v_scroll_results.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=v_scroll_results.set)
        h_scroll_results = ttk.Scrollbar(tree_frame_right, orient="horizontal", command=self.tree.xview)
        h_scroll_results.grid(row=1, column=0, sticky="ew")
        self.tree.configure(xscrollcommand=h_scroll_results.set)
        self.tree.bind('<ButtonRelease-1>', self.on_tree_click)
        self.tree.bind('<Shift-MouseWheel>', self._on_shift_mouse_wheel_tree)
        self.tree.tag_configure("red", foreground="red")
        self.tree.tag_configure("black", foreground="black")

        self.label_messages = ctk.CTkLabel(self.right_frame, text=self.tr("messages_label"), font=APP_FONT_BOLD)
        self.label_messages.grid(row=2, column=0, sticky="ew", pady=(2,0), padx=5)
        message_frame_right = ctk.CTkFrame(self.right_frame, fg_color="transparent")
        message_frame_right.grid(row=3, column=0, sticky="nsew", pady=(0,5), padx=5)
        message_frame_right.grid_columnconfigure(0, weight=1)
        message_frame_right.grid_rowconfigure(0, weight=1)

        self.message_tree = ttk.Treeview(message_frame_right, columns=("message",), show="headings", height=5)
        self.message_tree.heading("message", text=self.tr("message_tree_col_message"))
        self.message_tree.column("message", width=1000, minwidth=250, stretch=tk.NO, anchor="w")
        self.message_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll_messages = ttk.Scrollbar(message_frame_right, orient="vertical", command=self.message_tree.yview)
        v_scroll_messages.grid(row=0, column=1, sticky="ns")
        self.message_tree.configure(yscrollcommand=v_scroll_messages.set)
        h_scroll_messages = ttk.Scrollbar(message_frame_right, orient="horizontal", command=self.message_tree.xview)
        h_scroll_messages.grid(row=1, column=0, sticky="ew")
        self.message_tree.configure(xscrollcommand=h_scroll_messages.set)
        self.message_tree.bind('<Shift-MouseWheel>', self._on_shift_mouse_wheel_message_tree)

    def _bind_global_events(self):
        """綁定全域快捷鍵和拖放事件。"""
        self.root.bind('<Control-z>', self.undo)
        self.root.bind('<Control-Key-Z>', self.undo)
        self.root.bind('<Control-y>', self.redo)
        self.root.bind('<Control-Key-Y>', self.redo)
        self.root.bind('<Control-s>', lambda event: self.save_file())
        self.root.bind('<Control-S>', lambda event: self.save_file())
        self.root.bind('<Control-a>', lambda event: self.select_all(event))
        self.root.bind('<Control-f>', lambda event: self.focus_search())

        if hasattr(self, 'entry_search') and self.entry_search:
            self.entry_search.bind('<Return>', lambda event: self.search_text())
            self.entry_search.bind('<KP_Enter>', lambda event: self.search_text())

        self.root.drop_target_register(DND_FILES)
        self.root.dnd_bind('<<Drop>>', self.drop_files)

    def _create_tab_view(self):
        # Store current content to restore it after recreating tabs
        current_text_content_val = ""
        current_formatted_preview_text_val = ""
        current_tab_selected_name = ""

        # Check if text_content exists and is a valid widget before trying to get its content
        if hasattr(self, 'text_content') and self.text_content and self.text_content.winfo_exists():
            current_text_content_val = self.text_content.get("1.0", tk.END + "-1c")
        if hasattr(self, 'formatted_preview_text') and self.formatted_preview_text and self.formatted_preview_text.winfo_exists():
            current_formatted_preview_text_val = self.formatted_preview_text.get("1.0", tk.END + "-1c")
        if hasattr(self, 'tab_view') and self.tab_view and self.tab_view.winfo_exists():
            current_tab_selected_name = self.tab_view.get()
            self.tab_view.destroy() # Destroy existing tabview to recreate

        self.tab_view = ctk.CTkTabview(self.center_frame, command=self.on_tab_change)
        if hasattr(self.tab_view, "_segmented_button") and self.tab_view._segmented_button is not None:
            self.tab_view._segmented_button.configure(font=APP_FONT)
        else:
            print(f"{self.tr('warning_title')}: {self.tr('ctk_tabview_font_error')}")
        self.tab_view.grid(row=1, column=0, sticky="nsew", padx=5, pady=(0,5))

        self.tab_text_edit_page = self.tab_view.add(self.tr("tab_text_edit"))
        self.tab_formatted_replace_page = self.tab_view.add(self.tr("tab_formatted_replace"))

        # Recreate textboxes and bind events
        self.text_content = ctk.CTkTextbox(self.tab_text_edit_page, wrap="word", font=(APP_FONT[0], self.text_editor_font_size), state="disabled")
        self.text_content.pack(fill="both", expand=True, padx=0, pady=0)
        self.text_content.bind("<KeyRelease>", self.on_text_content_key_release)
        self.text_content.bind("<<Paste>>", self.on_text_content_key_release)
        self.text_content.bind("<Delete>", self.on_text_content_key_release)
        self.text_content.bind("<BackSpace>", self.on_text_content_key_release)
        # Fix: Ensure event is passed to undo/redo/save/select_all methods
        self.text_content.bind('<Control-y>', self.redo)
        self.text_content.bind('<Control-Y>', self.redo)
        self.text_content.bind('<Control-z>', self.undo)
        self.text_content.bind('<Control-Z>', self.undo)
        # 回傳 "break"，避免事件再傳到 root 的 Ctrl+S 綁定而存檔兩次
        self.text_content.bind('<Control-s>', lambda event: (self.save_file(event=event), "break")[1])
        self.text_content.bind('<Control-S>', lambda event: (self.save_file(event=event), "break")[1])
        self.text_content.bind('<Control-a>', self.select_all_text)
        self.text_content.bind('<Control-MouseWheel>', self._on_ctrl_mouse_wheel)
        self.text_content.bind('<Control-Button-4>', self._on_ctrl_mouse_wheel)
        self.text_content.bind('<Control-Button-5>', self._on_ctrl_mouse_wheel)
        self.text_content.bind('<Control-plus>', self._on_ctrl_plus_minus)
        self.text_content.bind('<Control-minus>', self._on_ctrl_plus_minus)
        self.text_content.bind('<Control-KP_Add>', self._on_ctrl_plus_minus)
        self.text_content.bind('<Control-KP_Subtract>', self._on_ctrl_plus_minus)
        self.text_content.tag_config("highlight", foreground="red")

        self.formatted_replace_content_frame = ctk.CTkFrame(self.tab_formatted_replace_page, fg_color="transparent")
        self.formatted_replace_content_frame.pack(fill="both", expand=True, padx=0, pady=0)

        self.label_formatted_replace_info = ctk.CTkLabel(self.formatted_replace_content_frame,
                                                         text=self.tr("formatted_replace_info_label"),
                                                         font=APP_FONT, wraplength=450, justify="left")
        self.label_formatted_replace_info.pack(padx=20, pady=(10, 5), anchor="w")

        self.formatted_preview_text = ctk.CTkTextbox(self.formatted_replace_content_frame, wrap="word", font=(APP_FONT[0], self.text_editor_font_size), state="disabled")
        self.formatted_preview_text.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        self.formatted_preview_text.tag_config("highlight", foreground="red")
        self.formatted_preview_text.bind('<Control-MouseWheel>', self._on_ctrl_mouse_wheel)
        self.formatted_preview_text.bind('<Control-Button-4>', self._on_ctrl_mouse_wheel)
        self.formatted_preview_text.bind('<Control-Button-5>', self._on_ctrl_mouse_wheel)
        self.formatted_preview_text.bind('<Control-plus>', self._on_ctrl_plus_minus)
        self.formatted_preview_text.bind('<Control-minus>', self._on_ctrl_plus_minus)
        self.formatted_preview_text.bind('<Control-KP_Add>', self._on_ctrl_plus_minus)
        self.formatted_preview_text.bind('<Control-KP_Subtract>', self._on_ctrl_plus_minus)

        # Restore content and set selected tab
        if current_text_content_val:
            self.text_content.configure(state="normal") # Temporarily enable to insert
            self.text_content.insert("1.0", current_text_content_val)
            self.text_content.configure(state="disabled") # Restore state based on logic in on_tab_change
        if current_formatted_preview_text_val:
            self.formatted_preview_text.configure(state="normal") # Temporarily enable to insert
            self.formatted_preview_text.insert("1.0", current_formatted_preview_text_val)
            self.formatted_preview_text.configure(state="disabled") # Restore state based on logic in on_tab_change

        # Determine the target tab name based on current language
        target_tab_name = ""
        # Prioritize matching by current translated name first
        if current_tab_selected_name == self.tr("tab_text_edit"):
            target_tab_name = self.tr("tab_text_edit")
        elif current_tab_selected_name == self.tr("tab_formatted_replace"):
            target_tab_name = self.tr("tab_formatted_replace")
        # Fallback to English internal keys if the exact translated name isn't found (e.g., first run after language change)
        elif current_tab_selected_name == "Plain Text Edit":
            target_tab_name = self.tr("tab_text_edit")
        elif current_tab_selected_name == "Formatted Replace":
            target_tab_name = self.tr("tab_formatted_replace")
        else: # Default to first tab if no specific tab was selected or old name is unrecognized
            if self.tab_view._segmented_button.cget("values"):
                target_tab_name = self.tab_view._segmented_button.cget("values")[0]


        if target_tab_name and target_tab_name in self.tab_view._tab_dict:
            self.tab_view.set(target_tab_name)
        else:
            if self.tab_view._segmented_button.cget("values"):
                self.tab_view.set(self.tab_view._segmented_button.cget("values")[0])

    def _post_to_ui(self, func, *args, **kwargs):
        """背景執行緒用：把要在主執行緒執行的工作放進佇列。"""
        self._ui_queue.put((func, args, kwargs))

    def _drain_ui_queue(self):
        try:
            while True:
                func, args, kwargs = self._ui_queue.get_nowait()
                try:
                    func(*args, **kwargs)
                except Exception:
                    traceback.print_exc()
        except queue.Empty:
            pass
        try:
            self.root.after(50, self._drain_ui_queue)
        except tk.TclError:
            pass # 視窗已關閉

    def _read_txt(self, path):
        """依「此檔已確定的編碼 → 預設編碼 → 自動偵測」讀取 TXT。"""
        return read_text_file(path, self.lang_code, self.file_info.get(path, {}).get("encoding"), self.default_encoding)

    def _on_case_sensitive_toggle(self):
        self.case_sensitive = bool(self.case_sensitive_var.get())
        self._save_settings()
        self._highlight_active_editor()

    def _on_backup_toggle(self):
        self.backup_on_save = bool(self.backup_var.get())
        self._save_settings()

    def _refresh_encoding_menu(self):
        if not hasattr(self, 'encoding_menu'):
            return
        if self.current_file and self.current_file_type == 'txt' and not self._batch_running and not self._current_load_failed:
            enc = self.file_info.get(self.current_file, {}).get("encoding")
            self.encoding_menu.configure(state="normal")
            self.encoding_menu_var.set(encoding_display_name(enc) if enc else "—")
        else:
            self.encoding_menu_var.set("—")
            self.encoding_menu.configure(state="disabled")

    def _on_encoding_selected(self, label):
        code = next((c for c, l in ENCODING_CHOICES if l == label), None)
        path = self.current_file
        if not code or not path or self.current_file_type != 'txt' or self._batch_running:
            self._refresh_encoding_menu()
            return
        self._flush_pending_edit()
        info = dict(self.file_info.get(path, {}))
        if code == info.get("encoding"):
            return
        name, disp = os.path.basename(path), encoding_display_name(code)
        unsaved_note = self.tr("encoding_change_unsaved_note") if path in self.modified_files else ""
        answer = messagebox.askyesnocancel(self.tr("encoding_change_title"),
                                           self.tr("encoding_change_message", filename=name, encoding=disp, unsaved_note=unsaved_note))
        if answer is None:
            self._refresh_encoding_menu()
            return
        if answer: # 是：用新編碼重新讀取磁碟上的檔案（修正亂碼）
            try:
                _, newline = decode_text_file(path, code)
            except (UnicodeDecodeError, OSError):
                messagebox.showwarning(self.tr("warning_title"), self.tr("encoding_decode_failed_msg", filename=name, encoding=disp))
                self._refresh_encoding_menu()
                return
            self.file_info[path] = {"encoding": code, "newline": newline, "manual": True}
            self._clear_memory_state(path)
            self._add_message("encoding_reloaded_msg", filename=name, encoding=disp)
            self.load_file_content(path)
        else: # 否：保留目前內容，存檔時改用新編碼（轉換編碼）
            text = self.modified_texts.get(path, self.current_text_content)
            try:
                text.encode(code)
            except UnicodeEncodeError:
                messagebox.showwarning(self.tr("warning_title"), self.tr("encoding_cannot_represent_msg", filename=name, encoding=disp))
                self._refresh_encoding_menu()
                return
            info.update(encoding=code, manual=True)
            self.file_info[path] = info
            self.modified_texts[path] = text
            self.modified_files.add(path)
            self._add_message("encoding_convert_on_save_msg", filename=name, encoding=disp)
            self.update_file_tree_display()
            self.update_word_count()
            self._refresh_encoding_menu()

    def update_font_size_from_slider(self, value):
        new_size = int(value)
        if new_size != self.text_editor_font_size:
            self.text_editor_font_size = new_size
            font_name = APP_FONT[0]
            if hasattr(self, 'text_content') and self.text_content.winfo_exists():
                self.text_content.configure(font=(font_name, self.text_editor_font_size))
            if hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists():
                self.formatted_preview_text.configure(font=(font_name, self.text_editor_font_size))
            # 同步更新輸入框的顯示值
            if hasattr(self, 'font_size_entry_var'):
                self.font_size_entry_var.set(str(self.text_editor_font_size))

    def _on_font_size_entry_change(self, event=None):
        try:
            new_size_str = self.font_size_entry_var.get().strip()
            new_size = int(new_size_str)
            # 限制字體大小在合理範圍內
            new_size = max(8, min(72, new_size))
            if new_size != self.text_editor_font_size:
                self.text_editor_font_size = new_size
                font_name = APP_FONT[0]
                if hasattr(self, 'text_content') and self.text_content.winfo_exists():
                    self.text_content.configure(font=(font_name, self.text_editor_font_size))
                if hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists():
                    self.formatted_preview_text.configure(font=(font_name, self.text_editor_font_size))
                # 同步更新 slider 的位置
                if hasattr(self, 'font_size_slider'):
                    self.font_size_slider.set(new_size)
            # 確保輸入框的值與實際字體大小一致 (可能因為限制範圍而改變)
            self.font_size_entry_var.set(str(self.text_editor_font_size))
        except ValueError:
            # 如果輸入無效，恢復到當前的字體大小
            if hasattr(self, 'font_size_entry_var'):
                self.font_size_entry_var.set(str(self.text_editor_font_size))


    def toggle_select_all(self):
        select_all_status = self.select_all_var.get()

        for file_path in self.files:
            self.selected_files[file_path] = select_all_status

        self.update_file_tree_display()

    def _on_shift_mouse_wheel_file_tree(self, event):
        if hasattr(self, 'file_tree') and self.file_tree.winfo_exists():
            if event.delta > 0: self.file_tree.xview_scroll(-TREEVIEW_SCROLL_STEP, "units")
            else: self.file_tree.xview_scroll(TREEVIEW_SCROLL_STEP, "units")
            return "break"

    def _on_shift_mouse_wheel_replace_tree(self, event):
        if hasattr(self, 'replace_tree') and self.replace_tree.winfo_exists():
            if event.delta > 0: self.replace_tree.xview_scroll(-TREEVIEW_SCROLL_STEP, "units")
            else: self.replace_tree.xview_scroll(TREEVIEW_SCROLL_STEP, "units")
            return "break"

    def _on_shift_mouse_wheel_tree(self, event):
        if hasattr(self, 'tree') and self.tree.winfo_exists():
            if event.delta > 0: self.tree.xview_scroll(-TREEVIEW_SCROLL_STEP, "units")
            else: self.tree.xview_scroll(TREEVIEW_SCROLL_STEP, "units")
            return "break"

    def _on_shift_mouse_wheel_message_tree(self, event):
        if hasattr(self, 'message_tree') and self.message_tree.winfo_exists():
            if event.delta > 0: self.message_tree.xview_scroll(-TREEVIEW_SCROLL_STEP, "units")
            else: self.message_tree.xview_scroll(TREEVIEW_SCROLL_STEP, "units")
            return "break"

    def _on_ctrl_mouse_wheel(self, event):
        if hasattr(self, 'font_size_slider') and self.font_size_slider.winfo_exists():
            current_value = self.font_size_slider.get()
            if event.delta > 0 or event.num == 4:
                new_value = min(self.font_size_slider.cget("to"), current_value + 1)
            else:
                new_value = max(self.font_size_slider.cget("from_"), current_value - 1)
            self.font_size_slider.set(new_value)
            self.update_font_size_from_slider(new_value)
        return "break"

    def _on_ctrl_plus_minus(self, event):
        if hasattr(self, 'font_size_slider') and self.font_size_slider.winfo_exists():
            current_value = self.font_size_slider.get()
            if event.keysym == "plus" or event.keysym == "KP_Add":
                new_value = min(self.font_size_slider.cget("to"), current_value + 1)
            elif event.keysym == "minus" or event.keysym == "KP_Subtract":
                new_value = max(self.font_size_slider.cget("from_"), current_value - 1)
            else:
                return
            self.font_size_slider.set(new_value)
            self.update_font_size_from_slider(new_value)
        return "break"

    def select_all_text(self, event=None):
        focused_widget = self.root.focus_get()
        if isinstance(focused_widget, (tk.Text, ctk.CTkTextbox)):
            focused_widget.tag_add(tk.SEL, "1.0", tk.END)
            focused_widget.mark_set(tk.INSERT, "1.0")
            focused_widget.see(tk.INSERT)
            return 'break'
        elif isinstance(focused_widget, (tk.Entry, ctk.CTkEntry)):
            focused_widget.select_range(0, tk.END)
            return 'break'
        return None

    def focus_search(self):
        if hasattr(self, 'entry_search') and self.entry_search.winfo_exists():
            self.entry_search.focus_set()
            self.entry_search.select_range(0, tk.END)

    def update_select_all_state(self):
        if not (hasattr(self, 'select_all_var') and hasattr(self, 'files') and self.files): return
        all_selected = True
        any_selected = False
        if not self.files: all_selected = False
        else:
            for f_path in self.files:
                if self.selected_files.get(f_path, False): any_selected = True
                else: all_selected = False
        self.select_all_var.set(all_selected)

    def _highlight_active_editor(self, search_term=None):
        if search_term is None:
            search_term_to_use = self.entry_search.get() if hasattr(self, 'entry_search') else ""
        else:
            search_term_to_use = search_term

        if hasattr(self, 'text_content') and self.text_content.winfo_exists():
            self.text_content.tag_remove("highlight", "1.0", tk.END)
        if hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists():
            self.formatted_preview_text.tag_remove("highlight", "1.0", tk.END)

        if not search_term_to_use or not self.current_file:
            return

        editor_to_highlight = None
        current_tab_name = self.tab_view.get() if hasattr(self, 'tab_view') else ""

        if current_tab_name == self.tr("tab_text_edit") and \
           hasattr(self, 'text_content') and self.text_content.winfo_exists():
            editor_to_highlight = self.text_content
        elif current_tab_name == self.tr("tab_formatted_replace") and \
             hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists():
             editor_to_highlight = self.formatted_preview_text

        if not editor_to_highlight:
            return

        start_pos = "1.0"
        while True:
            match_var = tk.IntVar()
            start_pos = editor_to_highlight.search(search_term_to_use, start_pos, tk.END, nocase=not self.case_sensitive, count=match_var)
            if not start_pos or match_var.get() == 0:
                break
            end_pos = f"{start_pos}+{match_var.get()}c"
            editor_to_highlight.tag_add("highlight", start_pos, end_pos)
            start_pos = end_pos

    def _clear_text_editor(self):
        if hasattr(self, 'text_content') and self.text_content.winfo_exists():
            self.text_content.configure(state="normal")
            self.text_content.delete("1.0", tk.END)
            self.text_content.tag_remove("highlight", "1.0", tk.END)

    def _clear_formatted_preview(self):
        if hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists():
            self.formatted_preview_text.configure(state="normal")
            self.formatted_preview_text.delete("1.0", tk.END)
            self.formatted_preview_text.tag_remove("highlight", "1.0", tk.END)
            self.formatted_preview_text.configure(state="disabled")

    def on_text_content_key_release(self, event=None):
        # 延遲 250ms 再處理：避免每按一個鍵就重建整個檔案列表、重新高亮全文
        if self._is_undoing_redoing or not self.current_file or not self._is_text_editor_enabled:
             return
        if self._editor_refresh_job:
            self.root.after_cancel(self._editor_refresh_job)
        self._editor_refresh_job = self.root.after(250, self._process_editor_change)

    def _flush_pending_edit(self):
        """切換檔案、儲存、批次等動作前，立即處理尚未處理的編輯，避免最後幾個字遺失。"""
        if self._editor_refresh_job:
            self.root.after_cancel(self._editor_refresh_job)
            self._editor_refresh_job = None
            self._process_editor_change()

    def _process_editor_change(self):
        self._editor_refresh_job = None
        if self._is_undoing_redoing or not self.current_file or not self._is_text_editor_enabled:
            return
        # 修正：原本用 .strip()，會刪掉開頭縮排與結尾空行並存回檔案
        current_editor_content = self.text_content.get("1.0", "end-1c")
        previous_content = self.modified_texts.get(self.current_file, self.current_text_content)

        if current_editor_content != previous_content:
            was_modified = self.current_file in self.modified_files
            self.modified_files.add(self.current_file)
            self.modified_texts[self.current_file] = current_editor_content
            # 修正：手動編輯後，舊的 Document 物件已過時；若保留，儲存時會用它而丟掉手動修改
            if self.current_file_type == 'docx': # 保留原文件作為寫回的基礎，存檔時只改變動的段落
                self.docx_text_dirty.add(self.current_file)
            self._save_text_content_state(current_editor_content)
            if not was_modified:
                self.update_file_tree_display()
        self.update_word_count()
        self._highlight_active_editor(self.entry_search.get())
        self._update_undo_redo_buttons() # 在內容改變時更新按鈕狀態

    def _save_text_content_state(self, content):
        if not self.undo_stack or self.undo_stack[-1] != content:
            self.undo_stack.append(content)
            if len(self.undo_stack) > self.undo_limit:
                self.undo_stack.pop(0)
            self.redo_stack = []
            self._update_undo_redo_buttons() # 狀態改變時更新按鈕

    def undo(self, event=None):
        self._flush_pending_edit()
        if len(self.undo_stack) > 1 and self.current_file and self._is_text_editor_enabled:
            self._is_undoing_redoing = True
            last_state = self.undo_stack.pop()
            self.redo_stack.append(last_state)
            content_to_restore = self.undo_stack[-1]

            current_pos = self.text_content.index(tk.INSERT)
            self.text_content.configure(state="normal")
            self.text_content.delete("1.0", tk.END)
            self.text_content.insert("1.0", content_to_restore)
            try: self.text_content.mark_set(tk.INSERT, current_pos)
            except tk.TclError: self.text_content.mark_set(tk.INSERT, tk.END)

            self.modified_texts[self.current_file] = content_to_restore
            if self.current_file_type == 'docx': # 保留原文件作為寫回的基礎，存檔時只改變動的段落
                self.docx_text_dirty.add(self.current_file)
            self.modified_files.add(self.current_file)
            self.update_word_count()
            self.update_file_tree_display()
            self._is_undoing_redoing = False
            self._highlight_active_editor(self.entry_search.get())
            self._update_undo_redo_buttons() # 執行後更新按鈕
        return "break"


    def redo(self, event=None):
        self._flush_pending_edit()
        if self.redo_stack and self.current_file and self._is_text_editor_enabled:
            self._is_undoing_redoing = True
            content_to_restore = self.redo_stack.pop()
            self.undo_stack.append(content_to_restore)

            current_pos = self.text_content.index(tk.INSERT)
            self.text_content.configure(state="normal")
            self.text_content.delete("1.0", tk.END)
            self.text_content.insert("1.0", content_to_restore)
            try: self.text_content.mark_set(tk.INSERT, current_pos)
            except tk.TclError: self.text_content.mark_set(tk.INSERT, tk.END)

            self.modified_texts[self.current_file] = content_to_restore
            if self.current_file_type == 'docx': # 保留原文件作為寫回的基礎，存檔時只改變動的段落
                self.docx_text_dirty.add(self.current_file)
            self.modified_files.add(self.current_file)
            self.update_word_count()
            self.update_file_tree_display()
            self._is_undoing_redoing = False
            self._highlight_active_editor(self.entry_search.get())
            self._update_undo_redo_buttons() # 執行後更新按鈕
        return "break"

    def _update_undo_redo_buttons(self):
        """更新復原和重做按鈕的啟用/禁用狀態。"""
        if hasattr(self, 'btn_undo'):
            # 只有當純文字編輯器啟用且有可復原的內容時，才啟用復原按鈕
            self.btn_undo.configure(state="normal" if self._is_text_editor_enabled and len(self.undo_stack) > 1 else "disabled")
        if hasattr(self, 'btn_redo'):
            # 只有當純文字編輯器啟用且有可重做的內容時，才啟用重做按鈕
            self.btn_redo.configure(state="normal" if self._is_text_editor_enabled and self.redo_stack else "disabled")


    def on_tab_change(self, event=None):
        if not hasattr(self, 'tab_view') or not hasattr(self, 'text_content') or \
           not hasattr(self, 'formatted_preview_text'):
            return

        self._flush_pending_edit()
        active_tab_display_name = self.tab_view.get()
        is_file_loaded = bool(self.current_file) and not self._current_load_failed and not self._batch_running

        if active_tab_display_name == self.tr("tab_text_edit"):
            self.text_content.configure(state="normal" if is_file_loaded else "disabled")
            self._is_text_editor_enabled = is_file_loaded
            # 這裡不直接設定 undo/redo 按鈕狀態，而是呼叫統一的更新函數
            self._update_undo_redo_buttons()
        else:
            self.text_content.configure(state="disabled")
            self._is_text_editor_enabled = False
            # 這裡不直接設定 undo/redo 按鈕狀態，而是呼叫統一的更新函數
            self._update_undo_redo_buttons()


        if active_tab_display_name == self.tr("tab_formatted_replace") and is_file_loaded:
            preview_content = self.modified_texts.get(self.current_file, self.current_text_content)
            self.formatted_preview_text.configure(state="normal")
            self.formatted_preview_text.delete("1.0", tk.END)
            self.formatted_preview_text.insert("1.0", preview_content)
            self.formatted_preview_text.configure(state="disabled")
        else:
            self.formatted_preview_text.configure(state="disabled")

        if bool(self.current_file) and not self._batch_running:
            self.btn_replace_text_edit.configure(state="normal" if active_tab_display_name == self.tr("tab_text_edit") else "disabled")
            self.btn_replace_formatted.configure(state="normal" if active_tab_display_name == self.tr("tab_formatted_replace") else "disabled")
        else:
            self.btn_replace_text_edit.configure(state="disabled")
            self.btn_replace_formatted.configure(state="disabled")

        self.update_word_count()
        self._highlight_active_editor(self.entry_search.get())

    def tr(self, key, **kwargs):
        current_lang_texts = LANGUAGES.get(self.lang_code)

        if current_lang_texts is None:
            default_lang_code = "zh-tw"
            if default_lang_code not in LANGUAGES and LANGUAGES:
                default_lang_code = list(LANGUAGES.keys())[0]
            current_lang_texts = LANGUAGES.get(default_lang_code, {})

        translation = current_lang_texts.get(key, key)

        if kwargs:
            try:
                return translation.format(**kwargs)
            except Exception:
                return translation
        return translation

    def open_help_dialog(self):
        help_win = ctk.CTkToplevel(self.root)
        help_win.title(self.tr("help_dialog_title"))
        help_win.resizable(True, True)
        
        # 視窗置中
        center_window(help_win, 600, 450)

        help_text_area = ctk.CTkTextbox(help_win, wrap="word", font=APP_FONT)
        help_text_area.pack(padx=10, pady=10, fill="both", expand=True)

        # 修正這裡：明確組合 help_content 和 help_author_info
        help_content_text = self.tr("help_content") + "\n" + \
                            self.tr("help_author_info") + "\n" + \
                            self.tr("help_completion_date")
        help_text_area.insert("1.0", help_content_text)
        help_text_area.configure(state="disabled")

        button_frame = ctk.CTkFrame(help_win, fg_color="transparent")
        button_frame.pack(pady=(0, 10))

        ok_button = ctk.CTkButton(button_frame, text=self.tr("ok_button"), command=help_win.destroy, font=APP_FONT)
        ok_button.pack()
        help_win.after(100, help_win.lift)
        help_win.grab_set()

    def open_settings_dialog(self):
        settings_win = ctk.CTkToplevel(self.root)
        settings_win.title(self.tr("settings_dialog_title"))
        settings_win.resizable(False, False)
        
        # 視窗置中
        center_window(settings_win, 340, 360)

        main_dialog_frame = ctk.CTkFrame(settings_win, fg_color="transparent")
        main_dialog_frame.pack(padx=20, pady=20, fill="both", expand=True)

        # 語言選擇
        lang_label = ctk.CTkLabel(main_dialog_frame, text=self.tr("language_select_label"), font=APP_FONT)
        lang_label.pack(pady=(0, 10), anchor="w")

        lang_var = tk.StringVar(value=self.lang_code)
        
        radio_button_container_lang = ctk.CTkFrame(main_dialog_frame, fg_color="transparent")
        radio_button_container_lang.pack(fill="x", expand=True, pady=(0,10))

        for code in LANGUAGES.keys():
            rb = ctk.CTkRadioButton(
                radio_button_container_lang,
                text=self.tr(f"lang_{code}"),
                variable=lang_var,
                value=code,
                font=APP_FONT
            )
            rb.pack(anchor="w", padx=10, pady=3)

        enc_label = ctk.CTkLabel(main_dialog_frame, text=self.tr("default_encoding_label"), font=APP_FONT)
        enc_label.pack(pady=(0, 5), anchor="w")
        auto_label = self.tr("encoding_auto")
        enc_values = [auto_label] + [lbl for _, lbl in ENCODING_CHOICES]
        enc_var = tk.StringVar(value=auto_label if self.default_encoding == "auto" else encoding_display_name(self.default_encoding))
        enc_menu = ctk.CTkOptionMenu(main_dialog_frame, values=enc_values, variable=enc_var, font=APP_FONT, dropdown_font=APP_FONT)
        enc_menu.pack(anchor="w", padx=10, pady=(0, 10))

        def apply_settings_and_close():
            new_lang_code = lang_var.get()
            chosen = enc_var.get()
            new_enc = "auto" if chosen == auto_label else next((c for c, l in ENCODING_CHOICES if l == chosen), "auto")
            if new_enc != self.default_encoding:
                self.default_encoding = new_enc
                # 未修改、且不是手動指定編碼的檔案，下次讀取時重新判斷
                for fp in list(self.file_info):
                    if fp not in self.modified_files and not self.file_info[fp].get("manual"):
                        self.file_info.pop(fp, None)
                if self.current_file and self.current_file_type == 'txt' and self.current_file not in self.modified_files:
                    self.load_file_content(self.current_file)
            
            # 應用語言
            if self.lang_code != new_lang_code:
                self.lang_code = new_lang_code
                if hasattr(self.root, 'lang_code'):
                    self.root.lang_code = self.lang_code
                self.refresh_ui_texts() # 刷新UI文字

            self._save_settings() # 儲存設定
            settings_win.destroy()

        apply_button = ctk.CTkButton(main_dialog_frame, text=self.tr("ok_button"), command=apply_settings_and_close, font=APP_FONT)
        apply_button.pack(pady=(10, 0), anchor="e")
        settings_win.after(100, settings_win.lift)
        settings_win.grab_set()

    def refresh_ui_texts(self):
        self.root.title(self.tr("app_title"))

        if hasattr(self, 'tooltip_app_help_button'): self.tooltip_app_help_button.update_text_key("help_tooltip")
        if hasattr(self, 'tooltip_app_settings_button'): self.tooltip_app_settings_button.update_text_key("settings_tooltip")

        if hasattr(self, 'label_folder'): self.label_folder.configure(text=self.tr("folder_section_label"))
        if hasattr(self, 'btn_browse'):
            if not self.folder_icon_img: self.btn_browse.configure(text=self.tr("browse_folder_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_browse'): self.tooltip_btn_browse.update_text_key("browse_folder_tooltip")
        # 更新新增檔案按鈕的文字和提示
        if hasattr(self, 'btn_add_files'):
            if not self.add_files_icon_img: self.btn_add_files.configure(text=self.tr("add_files_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_add_files'): self.tooltip_btn_add_files.update_text_key("add_files_tooltip")

        if hasattr(self, 'label_files'): self.label_files.configure(text=self.tr("loaded_files_label"))
        if hasattr(self, 'btn_sort_name'):
             self.btn_sort_name.configure(text=self.tr("sort_name_button"))
             if hasattr(self, 'tooltip_btn_sort_name'): self.tooltip_btn_sort_name.update_text_key("sort_name_tooltip")
        if hasattr(self, 'btn_sort_date'):
             self.btn_sort_date.configure(text=self.tr("sort_date_button"))
             if hasattr(self, 'tooltip_btn_sort_date'): self.tooltip_btn_sort_date.update_text_key("sort_date_tooltip")
        if hasattr(self, 'select_all_check'):
             self.select_all_check.configure(text=self.tr("select_all_checkbox"))
             if hasattr(self, 'tooltip_select_all_check'): self.tooltip_select_all_check.update_text_key("select_all_tooltip")
        if hasattr(self, 'btn_delete_selected'):
            if not self.delete_icon_img: self.btn_delete_selected.configure(text=self.tr("remove_selected_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_delete_selected'): self.tooltip_btn_delete_selected.update_text_key("remove_selected_tooltip")
        if hasattr(self, 'file_tree'):
            self.file_tree.heading("checkbox", text=self.tr("file_tree_col_checkbox"))
            self.file_tree.heading("filename", text=self.tr("file_tree_col_filename"))

        if hasattr(self, 'label_search_replace_title'): self.label_search_replace_title.configure(text=self.tr("search_replace_title_label"))
        if hasattr(self, 'auto_save_check'):
            self.auto_save_check.configure(text=self.tr("auto_save_checkbox"))
            if hasattr(self, 'tooltip_auto_save_check'): self.tooltip_auto_save_check.update_text_key("auto_save_tooltip")
        if hasattr(self, 'backup_check'): self.backup_check.configure(text=self.tr("backup_on_save_checkbox"))
        if hasattr(self, 'case_sensitive_check'): self.case_sensitive_check.configure(text=self.tr("case_sensitive_checkbox"))
        if hasattr(self, 'label_encoding'): self.label_encoding.configure(text=self.tr("encoding_label"))
        for tip in ("tooltip_backup_check", "tooltip_case_sensitive_check", "tooltip_encoding_menu"):
            if hasattr(self, tip): getattr(self, tip).hide_tooltip()
        if hasattr(self, 'label_search_input'): self.label_search_input.configure(text=self.tr("search_input_label"))
        if hasattr(self, 'entry_search') and hasattr(self, 'tooltip_entry_search'): self.tooltip_entry_search.update_text_key("search_input_tooltip")
        if hasattr(self, 'label_replace_input'): self.label_replace_input.configure(text=self.tr("replace_input_label"))
        if hasattr(self, 'entry_replace') and hasattr(self, 'tooltip_entry_replace'): self.tooltip_entry_replace.update_text_key("replace_input_tooltip")
        if hasattr(self, 'replace_rules_label'): self.replace_rules_label.configure(text=self.tr("replace_rules_list_label"))
        if hasattr(self, 'replace_tree'):
            self.replace_tree.heading("search", text=self.tr("replace_tree_col_search"))
            self.replace_tree.heading("replace", text=self.tr("replace_tree_col_replace"))
        if hasattr(self, 'btn_add_rule'):
            self.btn_add_rule.configure(text=self.tr("add_rule_button"))
            if hasattr(self, 'tooltip_btn_add_rule'): self.tooltip_btn_add_rule.update_text_key("add_rule_tooltip")
        if hasattr(self, 'btn_remove_rule'):
            self.btn_remove_rule.configure(text=self.tr("remove_rule_button"))
            if hasattr(self, 'tooltip_btn_remove_rule'): self.tooltip_btn_remove_rule.update_text_key("remove_rule_tooltip")
        if hasattr(self, 'btn_search'):
            if not self.search_icon_img: self.btn_search.configure(text=self.tr("search_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_search'): self.tooltip_btn_search.update_text_key("search_button_tooltip")
        if hasattr(self, 'btn_replace_text_edit'):
            self.btn_replace_text_edit.configure(text=self.tr("plain_text_batch_button"))
            if hasattr(self, 'tooltip_btn_replace_text_edit'): self.tooltip_btn_replace_text_edit.update_text_key("plain_text_batch_tooltip")
        if hasattr(self, 'btn_replace_formatted'):
            self.btn_replace_formatted.configure(text=self.tr("formatted_batch_button"))
            if hasattr(self, 'tooltip_btn_replace_formatted'): self.tooltip_btn_replace_formatted.update_text_key("formatted_batch_tooltip")
        if hasattr(self, 'btn_undo_batch'):
            if not self.batch_undo_icon_img: self.btn_undo_batch.configure(text=self.tr("undo_batch_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_undo_batch'): self.tooltip_btn_undo_batch.update_text_key("undo_batch_tooltip")

        self.update_word_count()
        if hasattr(self, 'btn_refresh_current'):
            if not self.refresh_icon_img: self.btn_refresh_current.configure(text=self.tr("refresh_current_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_refresh_current'): self.tooltip_btn_refresh_current.update_text_key("refresh_current_tooltip")

        # 刷新按鈕狀態
        self._update_undo_redo_buttons()

        if hasattr(self, 'btn_save_current'):
            if not self.save_icon_img: self.btn_save_current.configure(text=self.tr("save_current_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_save_current'): self.tooltip_btn_save_current.update_text_key("save_current_tooltip")
        if hasattr(self, 'btn_save_all'):
            if not self.save_all_icon_img: self.btn_save_all.configure(text=self.tr("save_all_button_text_no_icon"))
            if hasattr(self, 'tooltip_btn_save_all'): self.tooltip_btn_save_all.update_text_key("save_all_tooltip")

        # Recreate tabview to ensure correct localized names are used as internal keys
        self._create_tab_view()

        # Re-apply font size to newly created textboxes
        self.update_font_size_from_slider(self.text_editor_font_size)

        if hasattr(self, 'label_formatted_replace_info'): self.label_formatted_replace_info.configure(text=self.tr("formatted_replace_info_label"))

        if hasattr(self, 'label_results'): self.label_results.configure(text=self.tr("search_results_label"))
        if hasattr(self, 'tree'):
            self.tree.heading("filename", text=self.tr("search_tree_col_filename"))
            self.tree.heading("count", text=self.tr("search_tree_col_count"))
        if hasattr(self, 'label_messages'): self.label_messages.configure(text=self.tr("messages_label"))
        if hasattr(self, 'message_tree'):
            self.message_tree.heading("message", text=self.tr("message_tree_col_message"))

        # 更新字體大小輸入框的顯示
        if hasattr(self, 'font_size_entry_var'):
            self.font_size_entry_var.set(str(self.text_editor_font_size))

        self.on_tab_change() # 修正：重建分頁後編輯區預設為 disabled，切換語言後原本無法編輯
        self.root.update_idletasks()

    def update_word_count(self):
        if not (hasattr(self, 'label_word_count') and self.label_word_count.winfo_exists() and
                hasattr(self, 'label_current_file') and self.label_current_file.winfo_exists()):
            return

        content_to_count = ""
        if self.current_file:
            active_tab_display_name = ""
            if hasattr(self, 'tab_view') and self.tab_view.get():
                active_tab_display_name = self.tab_view.get()

            if active_tab_display_name == self.tr("tab_text_edit") and self._is_text_editor_enabled and \
               hasattr(self, 'text_content') and self.text_content.winfo_exists():
                content_to_count = self.text_content.get("1.0", tk.END).strip()
            elif active_tab_display_name == self.tr("tab_formatted_replace") and \
                 hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists():
                 content_to_count = self.formatted_preview_text.get("1.0", tk.END).strip()
            elif self.current_file:
                 content_to_count = self.modified_texts.get(self.current_file, self.current_text_content).strip()

        char_count = len(content_to_count) if content_to_count else 0

        current_file_display_text = self.tr("current_file_label_not_loaded")
        if self.current_file:
            base_filename = os.path.basename(self.current_file)
            current_file_display_text = f"*{base_filename}" if self.current_file in self.modified_files else base_filename

        self.label_current_file.configure(text=f"{self.tr('current_file_label_prefix')} {current_file_display_text}")

        word_count_display_text = self.tr("word_count_label_none")
        if self.current_file :
             word_count_display_text = f"{char_count}"
        self.label_word_count.configure(text=f"{self.tr('word_count_label_prefix')} {word_count_display_text}")

    def on_closing(self):
        if self._batch_running: # 批次中關閉可能讓自動儲存中斷
            messagebox.showwarning(self.tr("warning_title"), self.tr("batch_running_close_warning"))
            return
        self._save_settings() # 確保關閉時儲存設定
        self._flush_pending_edit()
        if self.modified_files:
            unsaved_files_basenames = [os.path.basename(f) for f in self.modified_files]

            file_list_str = "\n".join(unsaved_files_basenames[:10])
            if len(unsaved_files_basenames) > 10:
                file_list_str += "\n..."

            # 從 app_languages.py 載入翻譯字串
            msg_template = self.tr("unsaved_changes_on_close_message")
            formatted_msg = msg_template.format(count=len(unsaved_files_basenames), file_list=file_list_str)

            if messagebox.askyesno(self.tr("unsaved_changes_on_close_title"), formatted_msg):
                self.root.destroy()
        else:
            self.root.destroy()

    def _add_message(self, message_key_or_text, **kwargs):
        # 修正：背景執行緒直接操作 Tk 元件可能當機，改排程回主執行緒
        if threading.current_thread() is not threading.main_thread():
            self._post_to_ui(self._add_message, message_key_or_text, **kwargs)
            return
        if hasattr(self, 'message_tree') and self.message_tree.winfo_exists():
            timestamp = time.strftime("%H:%M:%S", time.localtime())

            display_message = ""
            # 優先嘗試作為翻譯鍵處理
            if isinstance(message_key_or_text, str) and message_key_or_text in LANGUAGES.get(self.lang_code, {}): # Check in current language dict
                translated_text = self.tr(message_key_or_text, **kwargs)
                display_message = translated_text
            # 如果不是翻譯鍵，但有 kwargs，嘗試作為格式化字串處理
            elif isinstance(message_key_or_text, str) and kwargs:
                try:
                    display_message = message_key_or_text.format(**kwargs)
                except (KeyError, ValueError): # 如果格式化失敗，就直接顯示原始字串
                    display_message = message_key_or_text
            # 如果只是純字串
            elif isinstance(message_key_or_text, str):
                 display_message = message_key_or_text
            # 其他情況，轉為字串
            else:
                display_message = str(message_key_or_text)

            self.message_tree.insert("", "end", values=(f"[{timestamp}] {display_message}",))
            self.message_tree.yview_moveto(1)
            self.root.after_idle(self.message_tree.update_idletasks)

    def load_folder(self, folder_path=None):
        if folder_path is None:
            folder_path = filedialog.askdirectory(title=self.tr("ask_directory_title"))
        if not folder_path:
            return
        self._flush_pending_edit()
        if self.modified_files: # 修正：原本會直接清空所有未儲存的修改
            if not messagebox.askyesno(self.tr("unsaved_changes_on_close_title"),
                                       self.tr("unsaved_changes_on_load_folder_message", count=len(self.modified_files))):
                return

        self.entry_folder.delete(0, tk.END)
        self.entry_folder.insert(0, folder_path)
        current_open_file_path = self.current_file

        self.files = []
        self.selected_files = {}
        self.search_results = {}
        self.modified_files = set()
        self.modified_docs = {}
        self.modified_texts = {}
        self.docx_text_dirty = set()
        self.file_timestamps = {}
        self.file_info = {}
        self.current_file = None
        self.current_file_type = None
        self.current_doc = None
        self.current_text_content = ""
        self._clear_text_editor()
        self._clear_formatted_preview()
        self.update_word_count()
        self.undo_stack = []
        self.redo_stack = []
        if hasattr(self, 'btn_undo_batch'): self.btn_undo_batch.configure(state="disabled")
        self.last_batch_originals.clear()

        loaded_count = 0
        try:
            for filename in os.listdir(folder_path):
                file_path = os.path.join(folder_path, filename)
                if os.path.isfile(file_path):
                    ext = os.path.splitext(filename)[1].lower().lstrip('.')
                    if ext in ['docx', 'txt'] and not filename.startswith('~$'):
                        self.files.append(file_path)
                        self.selected_files[file_path] = False
                        try:
                            self.file_timestamps[file_path] = os.path.getmtime(file_path)
                        except Exception as e_ts:
                             print(f"無法取得檔案時間戳記 {file_path}: {e_ts}")
                             self.file_timestamps[file_path] = 0
                        loaded_count += 1
        except Exception as e_list_dir:
            messagebox.showerror(self.tr("error_title"), self.tr("folder_read_error", folder_path=folder_path, error=str(e_list_dir)))
            self._add_message("folder_read_error_msg", folder_path=folder_path)
            self.files = []
            loaded_count = 0

        self.sort_files(self.sort_column, self.sort_reverse)
        self.update_file_tree_display()
        self.update_select_all_state()
        self.on_tab_change()
        self._update_undo_redo_buttons() # 載入文件夾時，更新撤銷/重做按鈕狀態

        if loaded_count > 0:
            self._add_message("files_loaded_from_folder_msg", count=loaded_count)
            if current_open_file_path and current_open_file_path in self.files:
                self.load_file_content(current_open_file_path)
        else:
            if folder_path:
                self._add_message("no_supported_files_in_folder_msg", folder_name=os.path.basename(folder_path))

    def add_files(self):
        file_paths = filedialog.askopenfilenames(
            title=self.tr("ask_files_title"),
            # 修正 filetypes 順序和描述，以確保 TXT 檔案可見或作為預設選項
            filetypes=[(self.tr("text_documents"), "*.txt"),  # 將 TXT 放在最前面
                       (self.tr("word_documents"), "*.docx"),
                       (self.tr("all_files"), "*.*")]
        )
        if not file_paths:
            return

        added_count = 0
        for item_path in file_paths:
            file_path = item_path.strip('{}')
            if os.path.isfile(file_path):
                ext = os.path.splitext(file_path)[1].lower().lstrip('.')
                if ext in ['docx', 'txt'] and not os.path.basename(file_path).startswith('~$'):
                    if file_path not in self.files:
                        self.files.append(file_path)
                        self.selected_files[file_path] = False
                        try:
                            self.file_timestamps[file_path] = os.path.getmtime(file_path)
                        except Exception as e_ts:
                            print(f"警告：載入檔案時間戳記失敗 {file_path}: {e_ts}")
                            self.file_timestamps[file_path] = 0
                        added_count += 1
                    else:
                        self._add_message("file_already_in_list_msg", filename=os.path.basename(file_path))
                else:
                    self._add_message("unsupported_file_type_msg", filename=os.path.basename(file_path))
            else:
                self._add_message("invalid_file_path_msg", filepath=file_path)

        if added_count > 0:
            self.sort_files(self.sort_column, self.sort_reverse)
            self.update_file_tree_display()
            self.update_select_all_state()
            self._add_message("files_added_msg", count=added_count)
            self._update_undo_redo_buttons()
        elif file_paths:
            self._add_message("no_supported_files_selected_msg")


    def drop_files(self, event):
        file_paths_str = self.root.tk.splitlist(event.data)
        files_to_add_paths = []
        folders_to_process = [] # <--- 這個列表用於儲存要處理的資料夾
        for item_path_str in file_paths_str:
            item_path = item_path_str.strip('{}')
            if os.path.isdir(item_path):
                folders_to_process.append(item_path) # 修正：直接添加到 folders_to_process
            elif os.path.isfile(item_path):
                files_to_add_paths.append(item_path)
        added_count_total = 0
        for folder_path in folders_to_process: # 這裡現在可以正確地遍歷已添加的資料夾
            try:
                for filename in os.listdir(folder_path):
                    file_path = os.path.join(folder_path, filename)
                    if os.path.isfile(file_path):
                        ext = os.path.splitext(filename)[1].lower().lstrip('.')
                        if ext in ['docx', 'txt'] and not filename.startswith('~$'):
                            if file_path not in self.files:
                                self.files.append(file_path)
                                self.selected_files[file_path] = False
                                try: self.file_timestamps[file_path] = os.path.getmtime(file_path)
                                except Exception: self.file_timestamps[file_path] = 0
                                added_count_total += 1
            except Exception as e_folder_drop:
                self._add_message("folder_read_error_msg", folder_path=os.path.basename(folder_path))
                print(f"拖曳資料夾 '{os.path.basename(folder_path)}' 時發生錯誤: {e_folder_drop}")
        for file_path in files_to_add_paths:
            ext = os.path.splitext(file_path)[1].lower().lstrip('.')
            if ext in ['docx', 'txt'] and not os.path.basename(file_path).startswith('~$'):
                if file_path not in self.files:
                    self.files.append(file_path)
                    self.selected_files[file_path] = False
                    try: self.file_timestamps[file_path] = os.path.getmtime(file_path)
                    except Exception: self.file_timestamps[file_path] = 0
                    added_count_total += 1
                else:
                     self._add_message("file_already_in_list_msg", filename=os.path.basename(file_path))
        if added_count_total > 0:
            self.sort_files(self.sort_column, self.sort_reverse)
            self.update_file_tree_display()
            self.update_select_all_state()
            self._add_message("drag_drop_added_msg", count=added_count_total)
            self._update_undo_redo_buttons() # 拖放文件時，更新撤銷/重做按鈕狀態
        elif file_paths_str:
             self._add_message("drag_drop_no_valid_items_msg")

    def sort_files(self, column, reverse=None):
        if column == self.sort_column and reverse is None:
            self.sort_reverse = not self.sort_reverse
        elif reverse is not None:
            self.sort_reverse = reverse
        else:
            self.sort_reverse = False
        self.sort_column = column

        if column == "filename":
            self.files.sort(key=lambda f: natural_sort_key(os.path.basename(f)), reverse=self.sort_reverse)
        elif column == "date":
            try:
                self.files.sort(key=lambda f: os.path.getmtime(f) if os.path.exists(f) else 0, reverse=self.sort_reverse)
            except FileNotFoundError:
                 print("排序時發生 FileNotFoundError，部分檔案可能已被刪除。")
        self.update_file_tree_display()

    def update_file_tree_display(self):
        if not (hasattr(self, 'file_tree') and self.file_tree.winfo_exists()): return

        # 獲取當前選中的項目
        current_focused_item = self.file_tree.focus() # 直接獲取焦點項目的iid

        self.file_tree.delete(*self.file_tree.get_children())

        for file_path in self.files:
            filename = os.path.basename(file_path)
            display_filename = f"*{filename}" if file_path in self.modified_files else filename
            checkbox_state = "☑" if self.selected_files.get(file_path, False) else "☐"

            tags = []
            # 優先處理修改狀態的標籤
            if file_path in self.modified_files:
                tags.append("red")

            # 再處理搜尋結果的標籤
            if file_path in self.search_results and self.search_results[file_path] > 0 :
                if "red" not in tags:
                     tags.append("blue") # 藍色表示有搜尋結果但未修改
                else:
                    tags.append("green") # 綠色表示既修改又有搜尋結果

            # 如果這個文件是當前選中的文件，應用選中的標籤
            if file_path == self.current_file:
                tags.append("selected_item_tag") # 應用深藍色標籤

            try:
                # 修正：原本再用 set() 把顯示文字蓋成完整路徑，導致「*」修改標記永遠看不到。
                # 完整路徑已存在 iid 中，直接用 iid 即可。
                self.file_tree.insert("", "end", values=(checkbox_state, display_filename), iid=file_path, tags=tuple(tags))
            except tk.TclError as e:
                 print(f"警告：Treeview 操作發生錯誤: {file_path} - {e}")

        # 重新選中之前有焦點的項目（如果它還存在）
        if current_focused_item and self.file_tree.exists(current_focused_item):
            self.file_tree.selection_set(current_focused_item)
            self.file_tree.focus(current_focused_item)
            # 確保選中的項目仍然應用 selected_item_tag
            current_tags = list(self.file_tree.item(current_focused_item, 'tags'))
            if "selected_item_tag" not in current_tags:
                current_tags.append("selected_item_tag")
                self.file_tree.item(current_focused_item, tags=tuple(current_tags))
            self.file_tree.see(current_focused_item) # 確保選中的項目可見


    def add_replace_rule(self):
        if not (hasattr(self, 'entry_search') and hasattr(self, 'entry_replace') and hasattr(self, 'replace_tree')):
            messagebox.showwarning(self.tr("warning_title"), self.tr("components_not_initialized_error"))
            return
        search_text = self.entry_search.get()
        replace_text = self.entry_replace.get()
        if not search_text:
            messagebox.showwarning(self.tr("warning_title"), self.tr("search_text_empty_warning"))
            return
        if any(s == search_text for s, _ in self.replace_rules_data.values()):
            messagebox.showwarning(self.tr("warning_title"), self.tr("search_text_already_in_rules_warning", search_text=search_text))
            return
        iid = self.replace_tree.insert("", "end", values=(search_text, replace_text))
        self.replace_rules_data[iid] = (search_text, replace_text)
        if hasattr(self, 'replace_tree') and self.replace_tree.winfo_exists():
            self.root.after_idle(self.replace_tree.update_idletasks)
        self.entry_search.delete(0, tk.END)
        self.entry_replace.delete(0, tk.END)

    def remove_replace_rule(self):
        if not (hasattr(self, 'replace_tree') and self.replace_tree.winfo_exists()):
            messagebox.showwarning(self.tr("warning_title"), self.tr("components_not_initialized_error"))
            return
        selected_items = self.replace_tree.selection()
        if not selected_items:
            # 修改提示訊息，讓使用者更清楚
            messagebox.showwarning(self.tr("info_title"), self.tr("select_rule_to_delete_info"))
            return
        for item in selected_items:
            self.replace_tree.delete(item)
            self.replace_rules_data.pop(item, None)
        if hasattr(self, 'replace_tree') and self.replace_tree.winfo_exists():
            self.root.after_idle(self.replace_tree.update_idletasks)

    def on_file_tree_click(self, event):
        if not (hasattr(self, 'file_tree') and self.file_tree.winfo_exists()): return

        # 清除所有項目上的 'selected_item_tag'
        for item_id in self.file_tree.get_children():
            current_tags = list(self.file_tree.item(item_id, 'tags'))
            if "selected_item_tag" in current_tags:
                current_tags.remove("selected_item_tag")
                self.file_tree.item(item_id, tags=tuple(current_tags))

        item_id = self.file_tree.identify_row(event.y)
        if not item_id or not self.file_tree.exists(item_id): return
        column_id = self.file_tree.identify_column(event.x)

        full_file_path = item_id # iid 就是完整路徑
        try:
            displayed_values = self.file_tree.item(item_id, "values")
            displayed_filename_in_tree = displayed_values[1]
        except (IndexError, TypeError):
            return

        if column_id == "#1":
            current_state = self.selected_files.get(full_file_path, False)
            new_state = not current_state
            self.selected_files[full_file_path] = new_state
            checkbox_state_char = "☑" if new_state else "☐"
            self.file_tree.item(item_id, values=(checkbox_state_char, displayed_filename_in_tree))
            self.update_select_all_state()
        elif column_id == "#2":
            # 選中該行並應用 selected_item_tag
            self.file_tree.selection_set(item_id)
            self.file_tree.focus(item_id)
            current_tags = list(self.file_tree.item(item_id, 'tags'))
            if "selected_item_tag" not in current_tags:
                current_tags.append("selected_item_tag")
                self.file_tree.item(item_id, tags=tuple(current_tags))

            if self.current_file == full_file_path: return

            self._flush_pending_edit()
            proceed_with_switch = True
            if self.current_file and self.current_file in self.modified_files:
                if self.auto_save_var.get():
                    self._add_message("auto_saving_modified_file_msg", filename=os.path.basename(self.current_file))
                    save_success = self.save_file(file_path_to_save=self.current_file)
                    if not save_success: proceed_with_switch = False
                else:
                    confirm_save = messagebox.askyesnocancel(
                        self.tr("save_changes_on_switch_title"),
                        self.tr("save_changes_on_switch_message", filename=os.path.basename(self.current_file))
                    )
                    if confirm_save is True:
                        save_success = self.save_file()
                        if not save_success: proceed_with_switch = False
                    elif confirm_save is False:
                        self._clear_memory_state(self.current_file)
                        self.update_file_tree_display()
                    else:
                        proceed_with_switch = False

                if not proceed_with_switch:
                    # 如果取消切換，重新選中之前的檔案
                    self.update_file_tree_display()
                    if self.current_file and self.file_tree.exists(self.current_file):
                        self.file_tree.selection_set(self.current_file)
                        self.file_tree.focus(self.current_file)
                    return
            if proceed_with_switch:
                self.load_file_content(full_file_path)

    def load_file_content(self, file_path):
        if not os.path.exists(file_path):
            self._handle_file_not_exist_on_load(file_path)
            return

        if self.current_file == file_path and file_path in self.file_timestamps:
            try:
                current_mod_time = os.path.getmtime(file_path)
                # 這裡檢查是否在外部被修改，且當前檔案在應用程式中未被標記為修改狀態
                # 或者雖然被標記為修改，但編輯器未啟用（表示修改不是通過手動編輯引起的，可能是批次處理）
                # 避免頻繁彈窗
                if current_mod_time > self.file_timestamps.get(file_path, 0) and \
                   (file_path not in self.modified_files or not self._is_text_editor_enabled) :

                    msg_title = self.tr("external_file_change_prompt_title")
                    unsaved_info = self.tr("external_file_change_prompt_unsaved_app") if file_path in self.modified_files else ""
                    msg_body = self.tr("external_file_change_prompt_message",
                                       filename=os.path.basename(file_path),
                                       unsaved_changes_info=unsaved_info)

                    if messagebox.askyesno(msg_title, msg_body):
                        # 如果用戶選擇重新載入，則丟棄應用程式中的修改狀態
                        self._clear_memory_state(file_path)
                    else:
                        # 如果用戶選擇不重新載入，則更新時間戳以避免再次提示，並保持當前應用程式中的狀態
                        self.file_timestamps[file_path] = current_mod_time
                        self._add_message("user_chose_not_to_reload_msg", filename=os.path.basename(file_path))
                        return
            except FileNotFoundError:
                 self._handle_file_not_exist_on_load(file_path)
                 return
            except OSError as e:
                 print(f"檢查時間戳時發生 OS 錯誤: {file_path} - {e}")

        if self._editor_refresh_job:
            self.root.after_cancel(self._editor_refresh_job)
            self._editor_refresh_job = None
        # 載入新文件時，清除舊的選取狀態
        if self.current_file and self.file_tree.exists(self.current_file):
            current_tags = list(self.file_tree.item(self.current_file, 'tags'))
            if "selected_item_tag" in current_tags:
                current_tags.remove("selected_item_tag")
                self.file_tree.item(self.current_file, tags=tuple(current_tags))
        self.current_file = file_path
        self._current_load_failed = False
        self.current_file_type = os.path.splitext(file_path)[1].lower().lstrip('.')
        self.current_doc = None
        self.current_text_content = ""

        self._clear_text_editor()
        self._clear_formatted_preview()
        self.text_content.configure(state="disabled")
        self.formatted_preview_text.configure(state="disabled")
        self._is_text_editor_enabled = False

        self.label_current_file.configure(text=f"{self.tr('current_file_label_prefix')} {self.tr('current_file_label_loading')}")
        self.label_word_count.configure(text=f"{self.tr('word_count_label_prefix')} {self.tr('word_count_label_none')}")

        threading.Thread(target=self._perform_file_load_in_background, args=(file_path,), daemon=True).start()

    def _handle_file_not_exist_on_load(self, file_path):
        messagebox.showerror(self.tr("error_title"), self.tr("file_not_exist_on_load_error", filename=os.path.basename(file_path)))
        if file_path in self.files: self.files.remove(file_path)
        self.selected_files.pop(file_path, None)
        self._clear_memory_state(file_path)
        self.file_timestamps.pop(file_path, None)
        self.file_info.pop(file_path, None)
        self.search_results.pop(file_path, None)
        self.last_batch_originals.pop(file_path, None)

        if self.current_file == file_path:
            self.current_file = None
            self.current_file_type = None
            self.current_doc = None
            self.current_text_content = ""
            self._clear_text_editor()
            self._clear_formatted_preview()
            self.undo_stack = []
            self.redo_stack = []
            self.update_word_count()
            self.on_tab_change()
            self._update_undo_redo_buttons() # 檔案不存在時也更新按鈕狀態

        self.update_file_tree_display()
        if hasattr(self, 'entry_search'):
            self.search_results = {fp: count for fp, count in self.search_results.items() if fp in self.files}
            self. _update_search_results_ui(self.search_results, self.entry_search.get())

    def _perform_file_load_in_background(self, file_path):
        """背景讀檔。結果一律交回主執行緒處理，並明確告知是否失敗（不再比對錯誤字串）。"""
        def done(content, doc=None, is_error=False):
            self._post_to_ui(self._update_ui_after_load, file_path, content, doc, is_error)
        try:
            ext = os.path.splitext(file_path)[1].lower().lstrip('.')
            loaded_doc_object = None
            if ext == 'txt':
                if file_path in self.modified_texts:
                    loaded_plain_text_content = self.modified_texts[file_path]
                else:
                    try:
                        loaded_plain_text_content, enc, newline = self._read_txt(file_path)
                    except OSError as e_open_txt:
                        self._add_message("load_txt_general_error_bg", filename=os.path.basename(file_path), error=str(e_open_txt))
                        done(self.tr("file_load_fail_ui_text"), is_error=True)
                        return
                    self.file_info[file_path] = dict(self.file_info.get(file_path, {}), encoding=enc, newline=newline)
                    self._add_message("file_loaded_with_encoding_msg", filename=os.path.basename(file_path), encoding=enc)
            elif ext == 'docx':
                if isinstance(self.modified_docs.get(file_path), docx.document.Document):
                    loaded_doc_object = self.modified_docs[file_path]
                else:
                    try:
                        loaded_doc_object = Document(file_path)
                    except Exception as e_load_docx:
                        self._add_message("load_docx_error_bg", filename=os.path.basename(file_path), error=str(e_load_docx))
                        done(self.tr("load_docx_error_ui", error=str(e_load_docx)), is_error=True)
                        return
                if file_path in self.modified_texts:
                    loaded_plain_text_content = self.modified_texts[file_path]
                else:
                    loaded_plain_text_content = docx_to_text(loaded_doc_object)
            else:
                self._add_message("unsupported_file_type_msg", filename=os.path.basename(file_path))
                done(self.tr("unsupported_file_type_msg", filename=os.path.basename(file_path)), is_error=True)
                return
            try:
                self.file_timestamps[file_path] = os.path.getmtime(file_path)
            except OSError:
                self.file_timestamps.setdefault(file_path, 0)
            done(loaded_plain_text_content, loaded_doc_object)
        except FileNotFoundError:
            self._post_to_ui(self._handle_file_not_exist_on_load, file_path)
        except Exception as e:
            self._add_message("file_load_error_bg", filename=os.path.basename(file_path), error=str(e))
            done(self.tr("file_load_fail_ui_text"), is_error=True)

    def _update_ui_after_load(self, file_path, plain_content, doc_object, is_load_error=False):
        if not (hasattr(self, 'text_content') and self.text_content.winfo_exists() and \
                hasattr(self, 'formatted_preview_text') and self.formatted_preview_text.winfo_exists()):
            return
        # 修正：使用者快速切換檔案時，較慢的舊載入結果會晚到；原本會把舊檔內容顯示在新檔名下，
        # 之後編輯／儲存就會寫錯檔案。現在直接忽略過期的結果。
        if file_path != self.current_file:
            return
        self._is_undoing_redoing = True
        self._clear_text_editor()
        self._clear_formatted_preview()

        self.text_content.configure(state="normal")
        self.text_content.insert("1.0", plain_content)
        self.formatted_preview_text.configure(state="normal")
        self.formatted_preview_text.insert("1.0", plain_content)
        self.formatted_preview_text.configure(state="disabled")

        if is_load_error:
            # 修正：原本載入失敗時編輯區仍可編輯，使用者可能把錯誤訊息存回檔案、覆蓋原檔
            self._current_load_failed = True
            self.undo_stack = []
            self.current_text_content = ""
            self.current_doc = None
        else:
            self._current_load_failed = False
            self.undo_stack = [plain_content]
            self.current_text_content = plain_content
            self.current_doc = doc_object if self.current_file_type == 'docx' else None
        self.redo_stack = []

        self._is_undoing_redoing = False
        self.update_word_count()
        self.on_tab_change()
        self.update_file_tree_display()
        if self.file_tree.exists(file_path):
            self.file_tree.selection_set(file_path)
            self.file_tree.focus(file_path)
            self.file_tree.see(file_path)
        self._update_undo_redo_buttons() # 載入文件後，更新撤銷/重做按鈕狀態
        self._refresh_encoding_menu()


    def reload_current_file_from_disk(self):
        if not self.current_file:
            messagebox.showwarning(self.tr("info_title"), self.tr("no_current_file_warning"))
            return
        if not os.path.exists(self.current_file):
            self._handle_file_not_exist_on_load(self.current_file)
            return

        self._flush_pending_edit()
        if self.current_file in self.modified_files:
            confirm_reload = messagebox.askyesno(
                self.tr("reload_confirm_title"),
                self.tr("reload_confirm_message", filename=os.path.basename(self.current_file))
            )
            if not confirm_reload:
                return

        self._clear_memory_state(self.current_file)

        self._add_message("reloading_from_disk_msg", filename=os.path.basename(self.current_file))
        self.load_file_content(self.current_file)

    def search_text(self):
        if not (hasattr(self, 'entry_search') and hasattr(self, 'tree')):
            self._add_message(self.tr("components_not_initialized_error"))
            return
        self._flush_pending_edit()
        search_term = self.entry_search.get()
        if not search_term:
            self.search_results = {}
            if hasattr(self, 'tree'): self.tree.delete(*self.tree.get_children())
            self._add_message(self.tr("please_enter_search_term_msg"))
            self._highlight_active_editor("")
            self.update_file_tree_display() # 清空搜尋結果後，也需要更新文件列表的顏色
            return

        selected_file_paths = [fp for fp, selected in self.selected_files.items() if selected and fp in self.files]
        if not selected_file_paths:
            messagebox.showwarning(self.tr("warning_title"), self.tr("please_select_files_to_search_msg"))
            self.search_results = {}
            if hasattr(self, 'tree'): self.tree.delete(*self.tree.get_children())
            self._add_message(self.tr("please_select_files_to_search_msg"))
            self._highlight_active_editor("")
            self.update_file_tree_display() # 沒有選擇文件，也要更新文件列表的顏色
            return

        self.search_results = {}
        for i in self.tree.get_children(): self.tree.delete(i)
        self._add_message("search_started_msg", count=len(selected_file_paths), search_term=search_term)
        self._highlight_active_editor("") # 每次新搜尋前清空高亮

        threading.Thread(target=self._perform_search_in_background,
                         args=(selected_file_paths, search_term, dict(self.modified_texts), dict(self.modified_docs),
                               set(self.docx_text_dirty), self.case_sensitive),
                         daemon=True).start()

    def _perform_search_in_background(self, file_paths, search_term, texts_snapshot, docs_snapshot, dirty_snapshot, case_sensitive):
        results = {}
        flags = 0 if case_sensitive else re.IGNORECASE
        pattern = re.compile(re.escape(search_term), flags)
        for file_path in file_paths:
            if not os.path.exists(file_path):
                self._add_message("search_error_file_not_found_msg", filename=os.path.basename(file_path))
                continue
            try:
                ext = os.path.splitext(file_path)[1].lower().lstrip('.')
                if ext == 'txt':
                    if file_path in texts_snapshot:
                        content_to_search = texts_snapshot[file_path]
                    else:
                        content_to_search = self._read_txt(file_path)[0]
                elif ext == 'docx':
                    if file_path in dirty_snapshot:
                        content_to_search = texts_snapshot[file_path]
                    elif docs_snapshot.get(file_path) is not None:
                        content_to_search = docx_search_text(docs_snapshot[file_path])
                    else:
                        content_to_search = docx_search_text(Document(file_path))
                else:
                    continue
                matches = len(pattern.findall(content_to_search))
                if matches > 0:
                    results[file_path] = matches
            except Exception as e:
                self._add_message("search_file_failed_msg", filename=os.path.basename(file_path), error=str(e))
        self._post_to_ui(self._update_search_results_ui, results, search_term)

    def _update_search_results_ui(self, results, search_term):
        if not (hasattr(self, 'tree') and self.tree.winfo_exists()): return
        self.search_results = results
        for i in self.tree.get_children(): self.tree.delete(i)
        if not results:
            self._add_message("search_completed_no_match_msg", search_term=search_term)
        else:
            sorted_results = sorted(results.items(), key=lambda item: item[1], reverse=True)
            for file_path, count in sorted_results:
                base_filename = os.path.basename(file_path)
                tags_sr = ("red",) # 預設標籤，如果檔案是修改過的
                if file_path not in self.modified_files: # 如果文件沒有被修改，就用藍色表示搜尋結果
                    tags_sr = ("blue",)
                else: # 如果文件同時被修改又有搜尋結果，用綠色表示
                    tags_sr = ("green",)

                # 顯示值只使用檔名，但 iid 使用完整路徑以便點擊時能找到檔案
                self.tree.insert("", "end", values=(base_filename, count), iid=file_path, tags=tags_sr)

            self._add_message("search_completed_matches_found_msg", search_term=search_term, count=len(results))
        self.update_file_tree_display()
        if self.current_file:
            self._highlight_active_editor(search_term)

    def on_tree_click(self, event):
        if not (hasattr(self, 'tree') and self.tree.winfo_exists()): return
        item_id = self.tree.identify_row(event.y)
        if not item_id or not self.tree.exists(item_id): return

        # item_id 就是完整的檔案路徑（在 insert 時設定的 iid）
        full_file_path = item_id
        if not full_file_path or full_file_path not in self.files:
             self._add_message("file_not_in_list_warning", filename=os.path.basename(full_file_path if full_file_path else item_id))
             return

        if full_file_path == self.current_file:
            return
        self._flush_pending_edit()
        proceed_with_switch_sr = True
        if self.current_file and self.current_file in self.modified_files:
            if self.auto_save_var.get():
                 self._add_message("auto_saving_modified_file_msg", filename=os.path.basename(self.current_file))
                 save_success_sr = self.save_file(file_path_to_save=self.current_file)
                 if not save_success_sr: proceed_with_switch_sr = False
            else:
                confirm_save_sr = messagebox.askyesnocancel(
                    self.tr("save_changes_on_switch_title"),
                    self.tr("save_changes_on_switch_message", filename=os.path.basename(self.current_file))
                )
                if confirm_save_sr is True:
                    save_success_sr = self.save_file()
                    if not save_success_sr: proceed_with_switch_sr = False
                elif confirm_save_sr is False:
                    self._clear_memory_state(self.current_file)
                    self.update_file_tree_display()
                else:
                    proceed_with_switch_sr = False

        if proceed_with_switch_sr:
            self.load_file_content(full_file_path)
            self.root.after(200, lambda: self._highlight_active_editor(self.entry_search.get()))

            if hasattr(self, 'tab_view') and hasattr(self.tab_view, "_segmented_button") and self.tab_view._segmented_button is not None:
                try:
                    first_tab_name_translated = self.tr("tab_text_edit")
                    if first_tab_name_translated in self.tab_view._tab_dict:
                        self.tab_view.set(first_tab_name_translated)
                    else:
                        if self.tab_view._segmented_button.cget("values"):
                             self.tab_view.set(self.tab_view._segmented_button.cget("values")[0])
                    self.on_tab_change()
                except Exception as e_tab_switch:
                    print(f"從搜尋結果切換tab時發生錯誤: {e_tab_switch}")

    def _set_batch_running(self, running):
        """批次執行中鎖住相關按鈕與編輯區，避免重複觸發或與背景執行緒互相覆蓋。"""
        self._batch_running = running
        state = "disabled" if running else "normal"
        for name in ("btn_replace_text_edit", "btn_replace_formatted", "btn_search", "btn_save_all",
                     "btn_save_current", "btn_delete_selected", "btn_browse", "btn_add_files", "case_sensitive_check"):
            if hasattr(self, name):
                getattr(self, name).configure(state=state)
        if running:
            self.btn_undo_batch.configure(state="disabled")
        self.on_tab_change()
        self._refresh_encoding_menu()

    def execute_replace_action(self, mode):
        if self._batch_running:
            return
        self._flush_pending_edit()
        replace_rules = [self.replace_rules_data[iid] for iid in self.replace_tree.get_children()
                         if iid in self.replace_rules_data]
        if not replace_rules:
            messagebox.showwarning(self.tr("warning_title"), self.tr("add_replace_rules_warning"))
            return
        selected_file_paths = [fp for fp in self.files if self.selected_files.get(fp)]
        if not selected_file_paths:
            messagebox.showwarning(self.tr("warning_title"), self.tr("at_least_one_file_error"))
            return

        auto_save = self.auto_save_var.get() # 在主執行緒讀取，背景執行緒不能碰 Tk 變數
        auto_save_info_line = self.tr("auto_save_enabled_info_line") if auto_save else ""
        if mode == "plain_text_batch":
            prefix = "plain"
        elif mode == "formatted_batch":
            prefix = "formatted"
        else:
            self._add_message("unknown_replace_mode_error", mode=mode)
            return

        confirm_msg = self.tr("confirm_%s_batch_message" % prefix, count=len(selected_file_paths), auto_save_info=auto_save_info_line)
        if not messagebox.askyesno(self.tr("confirm_%s_batch_title" % prefix), confirm_msg):
            self._add_message("user_cancelled_%s_batch_msg" % prefix)
            return
        self._add_message("starting_%s_batch_msg" % prefix, count=len(selected_file_paths))
        self._set_batch_running(True)
        snapshot = (dict(self.modified_texts), dict(self.modified_docs), set(self.docx_text_dirty))
        threading.Thread(target=self._perform_replace_in_background,
                         args=(selected_file_paths, replace_rules, prefix, auto_save, self.case_sensitive, snapshot),
                         daemon=True).start()

    def _perform_replace_in_background(self, file_paths, rules, mode, auto_save, case_sensitive, snapshot):
        """背景執行緒只計算結果，不修改共用狀態；結果交回主執行緒套用。"""
        texts_snapshot, docs_snapshot, dirty_snapshot = snapshot
        results = []
        total = len(file_paths)
        for index, file_path in enumerate(file_paths):
            name = os.path.basename(file_path)
            if (index + 1) % 10 == 0 or index == 0 or (index + 1) == total:
                self._add_message("batch_progress_msg", mode=mode, current=index + 1, total=total, filename=name)
            if not os.path.exists(file_path):
                self._add_message("batch_error_file_not_found_msg", filename=name)
                continue
            try:
                ext = os.path.splitext(file_path)[1].lower().lstrip('.')
                has_memory_state = file_path in texts_snapshot or file_path in docs_snapshot
                if not has_memory_state:
                    # 直接從磁碟讀取：記下此刻的修改時間，存檔時才能偵測之後被別的程式改過
                    self.file_timestamps[file_path] = os.path.getmtime(file_path)

                if ext == 'txt':
                    if file_path in texts_snapshot:
                        original = texts_snapshot[file_path]
                    else:
                        original, enc, newline = self._read_txt(file_path)
                        self.file_info.setdefault(file_path, {"encoding": enc, "newline": newline})
                    new_text = apply_rules_to_text(original, rules, case_sensitive)
                    if new_text == original:
                        continue
                    result = {"path": file_path, "text": new_text, "doc": None,
                              "backup": {"type": "txt", "content": original}}
                    self._add_message("txt_modified_in_memory_msg", filename=name)
                    if auto_save:
                        result["saved"] = self._save_file_content_to_disk(file_path, "txt", new_text, interactive=False)
                    results.append(result)

                elif ext == 'docx':
                    # 備份「批次前的記憶體狀態」：文件位元組 + 編輯區未寫回的文字
                    if docs_snapshot.get(file_path) is not None:
                        base_bytes = docx_to_bytes(docs_snapshot[file_path])
                    else:
                        with open(file_path, "rb") as f:
                            base_bytes = f.read()
                    dirty = file_path in dirty_snapshot
                    backup = {"type": "docx_state", "doc": base_bytes,
                              "text": texts_snapshot.get(file_path) if dirty else None}
                    doc = Document(io.BytesIO(base_bytes)) # 獨立副本，不動到記憶體中的原物件
                    if dirty:
                        apply_text_to_docx(doc, texts_snapshot[file_path])
                    if mode == "plain":
                        # 修正：原本建立空白文件，格式、圖片、表格全部消失；
                        # 現在把取代後的文字逐段寫回，只有被改到的字會變動
                        old_text = docx_to_text(doc)
                        new_text = apply_rules_to_text(old_text, rules, case_sensitive)
                        if new_text == old_text:
                            continue
                        apply_text_to_docx(doc, new_text)
                    else:
                        if replace_in_docx(doc, rules, case_sensitive) == 0:
                            continue
                    result = {"path": file_path, "text": docx_to_text(doc), "doc": doc, "backup": backup}
                    self._add_message("docx_modified_in_memory_msg", filename=name)
                    if auto_save:
                        result["saved"] = self._save_file_content_to_disk(file_path, "docx", doc, interactive=False)
                    results.append(result)
                else:
                    self._add_message("batch_skip_unsupported_type_msg", filename=name)
            except Exception as e_file_proc:
                self._add_message("batch_replace_file_error_msg", filename=name, error=str(e_file_proc))
                traceback.print_exc()

        self._post_to_ui(self._update_replace_results_ui, results)

    def _update_replace_results_ui(self, results):
        """在主執行緒套用批次結果。"""
        self.last_batch_originals = {}
        current_affected = False
        for r in results:
            path = r["path"]
            if path not in self.files: # 批次期間被移除的檔案
                continue
            self.last_batch_originals[path] = r["backup"]
            if r.get("saved"):
                self._clear_memory_state(path)
            else:
                # 自動儲存失敗或略過時，保留修改結果
                self.modified_texts[path] = r["text"]
                if r["doc"] is not None:
                    self.modified_docs[path] = r["doc"]
                self.docx_text_dirty.discard(path)
                self.modified_files.add(path)
            if path == self.current_file:
                current_affected = True

        self._set_batch_running(False)
        self.btn_undo_batch.configure(state="normal" if self.last_batch_originals else "disabled")
        if results:
            self._add_message("batch_replace_done_modified_msg", count=len(results))
        else:
            self._add_message("batch_replace_done_no_changes_msg")
        if current_affected:
            self.load_file_content(self.current_file)
        self.update_file_tree_display()
        if hasattr(self, 'entry_search') and self.entry_search.get():
            self.search_text()

    def undo_last_batch_replace(self):
        if not self.last_batch_originals:
            messagebox.showinfo(self.tr("info_title"), self.tr("no_batch_undo_available_info"))
            return
        confirm_msg = self.tr("confirm_undo_batch_message", count=len(self.last_batch_originals))
        if not messagebox.askyesno(self.tr("confirm_undo_batch_title"), confirm_msg):
            self._add_message("user_cancelled_undo_batch_msg")
            return
        self._add_message("starting_undo_batch_msg")
        restored_count = 0
        for file_path, original_data in self.last_batch_originals.items():
            if file_path not in self.files:
                continue
            name = os.path.basename(file_path)
            try:
                original_type = original_data.get("type")
                if original_type == "txt":
                    self.modified_texts[file_path] = original_data["content"]
                    self.modified_docs.pop(file_path, None)
                    self._add_message("txt_restored_in_memory_msg", filename=name)
                elif original_type == "docx_state":
                    restored_doc = Document(io.BytesIO(original_data["doc"]))
                    self.modified_docs[file_path] = restored_doc
                    if original_data.get("text") is not None:
                        self.modified_texts[file_path] = original_data["text"]
                        self.docx_text_dirty.add(file_path)
                    else:
                        self.modified_texts[file_path] = docx_to_text(restored_doc)
                        self.docx_text_dirty.discard(file_path)
                    self._add_message("docx_restored_in_memory_msg", filename=name)
                else:
                    self._add_message("cannot_undo_unknown_data_msg", filename=name)
                    continue
                self.modified_files.add(file_path)
                restored_count += 1
            except Exception as e_undo:
                self._add_message("undo_file_failed_msg", filename=name, error=str(e_undo))

        if restored_count > 0:
            self._add_message("undo_batch_done_restored_msg", count=restored_count)
        else:
            self._add_message("undo_batch_done_no_restore_msg")
        current_affected = self.current_file in self.last_batch_originals
        self.last_batch_originals = {}
        self.btn_undo_batch.configure(state="disabled")
        if current_affected:
            self.load_file_content(self.current_file)
        self.update_file_tree_display()
        self._update_undo_redo_buttons()


    def _save_file_content_to_disk(self, file_path, file_ext, content_or_doc, plain_text_content=None,
                                   text_dirty=False, interactive=True):
        """將記憶體中的內容寫入磁碟。
        - 先寫到暫存檔再替換，存到一半當機或磁碟滿時原檔不會被毀。
        - 「存檔前備份」開啟時，覆蓋前把舊檔複製成 .bak。
        - 檔案被其他程式改過時：互動模式詢問，背景模式略過並保留記憶體中的修改。
        - DOCX 在編輯區改過（text_dirty）時，只把有變動的段落寫回原文件，保留格式。
        interactive=False 時不可跳出對話框（背景執行緒呼叫）。
        """
        name = os.path.basename(file_path)
        tmp_path = file_path + ".saving.tmp"
        try:
            known = self.file_timestamps.get(file_path)
            try:
                current = os.path.getmtime(file_path)
            except OSError:
                current = None
            if current is not None and known and current > known + 0.001:
                if not interactive:
                    self._add_message("external_change_skip_save_msg", filename=name)
                    return False
                if not messagebox.askyesno(self.tr("external_change_overwrite_title"),
                                           self.tr("external_change_overwrite_message", filename=name)):
                    self._add_message("user_cancelled_overwrite_msg", filename=name)
                    return False

            if file_ext == 'txt':
                if content_or_doc is None:
                    self._add_message("txt_warn_modified_no_content", filename=name)
                    return False
                info = self.file_info.get(file_path, {})
                enc = info.get("encoding", "utf-8")
                newline = info.get("newline", "\n")
                try:
                    data = content_or_doc.replace("\n", newline).encode(enc)
                except UnicodeEncodeError: # 新內容含原編碼無法表示的字（例如 emoji），改存 UTF-8
                    enc = "utf-8"
                    data = content_or_doc.replace("\n", newline).encode(enc)
                    self.file_info[file_path] = dict(info, encoding=enc, newline=newline)
                    self._add_message("txt_encoding_fallback_utf8_msg", filename=name)
                with open(tmp_path, 'wb') as f:
                    f.write(data)
            elif file_ext == 'docx':
                doc = content_or_doc if isinstance(content_or_doc, docx.document.Document) else None
                if text_dirty:
                    if plain_text_content is None:
                        self._add_message("docx_warn_modified_no_plain_text", filename=name)
                        return False
                    if doc is None:
                        doc = Document(file_path)
                    # 修正：原本建立空白文件逐行寫入，格式、圖片、表格、頁首頁尾全部消失
                    apply_text_to_docx(doc, plain_text_content)
                    self._add_message("docx_save_from_plain_text_msg", filename=name)
                elif doc is not None:
                    self._add_message("docx_save_from_memory_formatted_msg", filename=name)
                else:
                    self._add_message("docx_warn_modified_no_plain_text", filename=name)
                    return False
                doc.save(tmp_path)
            else:
                self._add_message("unsupported_file_type_cannot_save_msg", filename=name)
                return False

            # 先把舊檔複製成 .bak.tmp，替換成功後才改名為 .bak；
            # 替換失敗（例如檔案正被 Word 開啟）時，原有的 .bak 不會被蓋掉
            bak_tmp = file_path + ".bak.tmp"
            if self.backup_on_save and os.path.exists(file_path):
                try:
                    shutil.copy2(file_path, bak_tmp)
                except OSError as e_bak:
                    self._add_message("backup_failed_msg", filename=name, error=str(e_bak))
                    os.remove(tmp_path)
                    return False
            try:
                os.replace(tmp_path, file_path)
            except PermissionError:
                # Windows 上檔案被其他程式開啟時無法覆蓋，屬於預期情況，不印除錯訊息
                for leftover in (tmp_path, bak_tmp):
                    try:
                        if os.path.exists(leftover):
                            os.remove(leftover)
                    except OSError:
                        pass
                self._add_message("file_locked_save_failed_msg", filename=name)
                if interactive:
                    messagebox.showwarning(self.tr("warning_title"), self.tr("file_locked_save_failed_msg", filename=name))
                return False
            if os.path.exists(bak_tmp):
                try:
                    os.replace(bak_tmp, file_path + ".bak")
                except OSError as e_bak:
                    self._add_message("backup_failed_msg", filename=name, error=str(e_bak))

            try:
                self.file_timestamps[file_path] = os.path.getmtime(file_path)
            except Exception as e_ts_save:
                 self._add_message("file_save_timestamp_error", filepath=name, error=str(e_ts_save))
            self._add_message("file_save_successful_msg", filename=name)
            return True

        except Exception as e_s:
            self._add_message("file_save_failed_error_message", filename=name, error=str(e_s))
            traceback.print_exc()
            for leftover in (tmp_path, file_path + ".bak.tmp"):
                try:
                    if os.path.exists(leftover):
                        os.remove(leftover)
                except OSError:
                    pass
            return False

    def _clear_memory_state(self, file_path):
        """丟棄某檔案在記憶體中的所有修改。"""
        self.modified_files.discard(file_path)
        self.modified_docs.pop(file_path, None)
        self.modified_texts.pop(file_path, None)
        self.docx_text_dirty.discard(file_path)
        self.docx_text_dirty.discard(file_path)

    def save_file(self, file_path_to_save=None, is_batch_save=False, event=None): # Add event parameter
        self._flush_pending_edit()
        target_file_path = file_path_to_save if file_path_to_save else self.current_file
        if not target_file_path:
            if not is_batch_save: messagebox.showwarning(self.tr("warning_title"), self.tr("no_file_to_save_warning"))
            return False
        if self._batch_running:
            return False
        if not os.path.exists(target_file_path):
            if not is_batch_save: messagebox.showerror(self.tr("error_title"), self.tr("file_not_exist_cannot_save_error", filename=os.path.basename(target_file_path)))
            self._add_message("file_not_exist_cannot_save_error", filename=os.path.basename(target_file_path))
            return False
        if target_file_path not in self.modified_files:
            if not is_batch_save: self._add_message("file_no_unsaved_changes_msg", filename=os.path.basename(target_file_path))
            return True

        self._add_message("saving_file_msg", filename=os.path.basename(target_file_path))
        file_ext_save = os.path.splitext(target_file_path)[1].lower().lstrip('.')
        if file_ext_save == 'txt':
            content_or_doc = self.modified_texts.get(target_file_path)
        else:
            content_or_doc = self.modified_docs.get(target_file_path)
        success = self._save_file_content_to_disk(
            target_file_path, file_ext_save, content_or_doc, self.modified_texts.get(target_file_path),
            text_dirty=target_file_path in self.docx_text_dirty, interactive=True)

        if success:
            self._clear_memory_state(target_file_path)
            if self.current_file == target_file_path:
                self.update_word_count()
            self.update_file_tree_display()
        return success

    def save_all_selected_files(self):
        self._flush_pending_edit()
        selected_and_modified_files = [
            fp for fp, selected in self.selected_files.items()
            if selected and fp in self.modified_files and fp in self.files
        ]
        if not selected_and_modified_files:
            messagebox.showinfo(self.tr("info_title"), self.tr("no_selected_modified_files_to_save_info"))
            return

        confirm_msg = self.tr("confirm_save_selected_message", count=len(selected_and_modified_files))
        if messagebox.askyesno(self.tr("confirm_save_selected_title"), confirm_msg):
            self._add_message("saving_all_selected_files_msg", count=len(selected_and_modified_files))

            saved_count = 0
            failed_count = 0
            for file_path in selected_and_modified_files:
                try:
                    if self.save_file(file_path_to_save=file_path, is_batch_save=True):
                        saved_count += 1
                    else:
                        failed_count += 1
                except Exception as e_batch_save:
                     failed_count +=1
                     self._add_message("batch_save_unexpected_error_msg", filename=os.path.basename(file_path), error=str(e_batch_save))
                     traceback.print_exc()

            if failed_count > 0:
                 messagebox.showwarning(self.tr("save_partial_fail_warning_title"),
                                        self.tr("save_partial_fail_warning_message", saved_count=saved_count, failed_count=failed_count))
                 self._add_message("all_selected_saved_done_msg", saved_count=saved_count, failed_count=failed_count)
            else:
                 messagebox.showinfo(self.tr("save_all_done_info_title"), self.tr("save_all_done_info_message", saved_count=saved_count))
                 self._add_message("all_selected_saved_done_msg", saved_count=saved_count, failed_count=0)

            self.update_file_tree_display()
            if self.current_file in selected_and_modified_files and self.current_file not in self.modified_files:
                self.update_word_count()
            self._highlight_active_editor(self.entry_search.get())
        else:
            self._add_message("user_cancelled_save_all_selected_msg")

    def delete_selected_files(self):
        self._flush_pending_edit()
        selected_to_remove = [fp for fp, selected in self.selected_files.items() if selected and fp in self.files]
        if not selected_to_remove:
            messagebox.showwarning(self.tr("warning_title"), self.tr("select_files_to_remove_from_list_warning"))
            return

        unsaved_in_selection = [fp for fp in selected_to_remove if fp in self.modified_files]
        unsaved_warning_line = ""
        if unsaved_in_selection:
            unsaved_basenames_short = [os.path.basename(f) for f in unsaved_in_selection[:5]]
            if len(unsaved_in_selection) > 5: unsaved_basenames_short.append("...")
            file_list_str_remove = "\n".join(unsaved_basenames_short)
            unsaved_warning_line = self.tr("unsaved_files_warning_prefix_line", count=len(unsaved_in_selection), file_list=file_list_str_remove)

        confirm_msg_remove = self.tr("confirm_remove_files_message", count=len(selected_to_remove), unsaved_warning=unsaved_warning_line)
        if messagebox.askyesno(self.tr("confirm_remove_files_title"), confirm_msg_remove):
            removed_count = 0
            for file_path in selected_to_remove:
                try:
                    if file_path in self.files: self.files.remove(file_path)
                    self.selected_files.pop(file_path, None)
                    self._clear_memory_state(file_path)
                    self.file_timestamps.pop(file_path, None)
                    self.file_info.pop(file_path, None)
                    self.search_results.pop(file_path, None)
                    self.last_batch_originals.pop(file_path, None)

                    # 如果移除的是當前開啟的檔案，清空編輯器並重置狀態
                    if self.current_file == file_path:
                        self.current_file = None
                        self.current_file_type = None
                        self.current_doc = None
                        self.current_text_content = ""
                        self._clear_text_editor()
                        self._clear_formatted_preview()
                        self.undo_stack = []
                        self.redo_stack = []
                        self.update_word_count()
                        self.on_tab_change()
                        self._update_undo_redo_buttons() # 移除當前檔案後，更新按鈕狀態

                    self._add_message("removed_from_list_msg", filename=os.path.basename(file_path))
                    removed_count += 1
                except Exception as e_remove:
                     self._add_message("remove_file_failed_msg", filename=os.path.basename(file_path), error=str(e_remove))

            if removed_count > 0:
                 self._add_message("files_removed_from_list_msg", count=removed_count)
                 messagebox.showinfo(self.tr("files_removed_done_info_title"), self.tr("files_removed_done_info_message", count=removed_count))

            self.update_file_tree_display()
            self.update_select_all_state()
            if hasattr(self, 'entry_search'):
                current_search_term = self.entry_search.get()
                self.search_results = {fp: count for fp, count in self.search_results.items() if fp in self.files}
                self._update_search_results_ui(self.search_results, current_search_term)
        else:
            self._add_message("user_cancelled_remove_files_msg")

    def select_all(self, event=None):
        widget = event.widget
        if widget == self.file_tree:
            self.select_all_var.set(not self.select_all_var.get())
            self.toggle_select_all()
            return "break"
        elif isinstance(widget, (tk.Text, tk.Entry, ctk.CTkEntry, ctk.CTkTextbox, ttk.Entry)):
            self.select_all_text(event)
            return "break"
        return None

# --- 主程式執行 ---
if __name__ == "__main__":
    root = DnDCTk()
    app = WordEditorApp(root)
    root.mainloop()
