from flask import Flask, request, render_template_string, jsonify
import openpyxl
import time
import uuid
import math
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN
import re
import gc
import ast
import operator
import datetime
import threading
import zipfile
import xml.etree.ElementTree as ET
import os
import tempfile

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 允許上傳最大 100 MB 檔案

# 資料庫 (全域變數)
history_db = {}
tasks_db = {}

# 純文字資料庫路徑 (與 app.py 放置於同一資料夾，可隨時用記事本編輯)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RATING_DB_TXT_PATH = os.path.join(BASE_DIR, "tainan_rating_db.txt")
ITEMS_DB_TXT_PATH = os.path.join(BASE_DIR, "tainan_items_db.txt")

# ==============================================================================
# 🏗️ 【台南水利調查表系統 - 集中參數設定區】
# ==============================================================================
TAINAN_RULES = {
    "default_max_row": 90,
    "summary_data_start_row": 8,    # 清冊明細資料開始列 (第 8 列起)
    "exclude_excel_hidden_cols": True,

    # 欄寬檢核設定
    "enable_col_width_check": True,
    "col_width_xml_offset": 0.63,
    "col_width_tolerance": 0.25,

    # 字體檢核設定 (淺橘色提醒；設為 True 即可啟用)
    "enable_font_check": False,
    "default_font_size": 12.0,

    # 工作表分類關鍵字
    "skip_keywords": ["照片", "地籍資料", "AA", "BB", "超植", "範本", "附表", "持分", "持份", "說明", "值"],
    "skip_exact_names": {"工作表1"},
    "rating_keywords": ["評點"],
    "survey_keywords": ["調查表"],
}

# ==============================================================================
# 📐 【三大工作表校對區塊定義區】
# ==============================================================================
SUMMARY_SECTIONS = [
    {
        "title": "發價清冊",
        "start_col": "B",
        "end_col": "X",
        "exclude_cols": ("F", "G", "H", "I", "J", "K", "T"),  # 強制不顯示 F~K、T 欄
        "require_print_area": False,
        "min_row_floor": 1,
    },
]

RATING_SECTIONS = [
    {"title": "建築改良物調查估價表", "start_col": "B", "end_col": "Q", "require_print_area": False, "min_row_floor": 1},
    {"title": "建物標示調查紀錄", "start_col": "T", "end_col": "AB", "require_print_area": True, "min_row_floor": 1},
]

SURVEY_SECTIONS = [
    {"title": "水利設施", "start_col": "C", "end_col": "N", "require_print_area": True, "min_row_floor": 7},
    {"title": "機械遷移", "start_col": "P", "end_col": "AA", "require_print_area": True, "min_row_floor": 7},
    {"title": "農林作物", "start_col": "AD", "end_col": "AP", "require_print_area": True, "min_row_floor": 7},
    {"title": "水產養殖", "start_col": "AR", "end_col": "BD", "require_print_area": True, "min_row_floor": 7},
    {"title": "墳墓遷葬", "start_col": "BF", "end_col": "BU", "require_print_area": True, "min_row_floor": 7},
]

# 評點表 T~AB 第 9~13 列粉裝造作項目定義
RATING_FINISH_ROWS = [
    (9, "外牆"),
    (10, "內牆"),
    (11, "天花板"),
    (12, "地板"),
    (13, "門窗"),
]

# 評點表 T~AB 四棟建物欄位組 (左欄, 右欄) -> U/V, W/X, Y/Z, AA/AB
RATING_BUILDING_COL_PAIRS = [
    (21, 22),
    (23, 24),
    (25, 26),
    (27, 28),
]

# ==============================================================================
# 📏 【各表標準欄寬設定區】
# ==============================================================================
PRESET_SUMMARY_WIDTHS = {
    "B": 10.13, "C": 20.00, "D": 14.63, "E": 8.63,
    "L": 6.00, "M": 6.00, "N": 11.50, "O": 12.00,
    "P": 18.75, "Q": 10.50, "R": 3.88, "S": 7.75,
    "U": 14.25, "V": 6.88, "W": 15.00, "X": 15.25,
}

PRESET_RATING_WIDTHS = {
    # 建築改良物調查估價表 (B~Q)
    "B": 10.13, "C": 20.00, "D": 14.63, "E": 8.63,
    "F": 6.00, "G": 6.00, "H": 11.50, "I": 12.00,
    "J": 18.75, "K": 10.50, "L": 3.88, "M": 7.75,
    "N": 14.25, "O": 6.88, "P": 15.00, "Q": 15.25,
    # 建物標示調查紀錄 (T~AB)
    "T": 12.00, "U": 9.50, "V": 15.00, "W": 9.50,
    "X": 15.00, "Y": 9.50, "Z": 15.00, "AA": 9.50, "AB": 15.00,
}

PRESET_SURVEY_WIDTHS = {
    # 水利設施 (C~N)
    "C": 10.13, "D": 23.00, "E": 18.00, "F": 23.00,
    "G": 10.00, "H": 8.50, "I": 14.00, "J": 8.75,
    "K": 23.00, "L": 6.88, "M": 12.00, "N": 19.25,
    # 機械遷移 (P~AA)
    "P": 10.13, "Q": 23.00, "R": 18.00, "S": 23.00,
    "T": 10.00, "U": 8.50, "V": 14.00, "W": 8.75,
    "X": 23.00, "Y": 6.88, "Z": 12.00, "AA": 15.25,
    # 農林作物 (AD~AP)
    "AD": 10.13, "AE": 18.00, "AF": 18.00, "AG": 23.00,
    "AH": 14.00, "AI": 14.00, "AJ": 4.50, "AK": 14.00,
    "AL": 8.75, "AM": 18.00, "AN": 6.88, "AO": 13.13, "AP": 13.75,
    # 水產養殖 (AR~BD)
    "AR": 10.13, "AS": 22.00, "AT": 11.00, "AU": 20.00,
    "AV": 15.50, "AW": 7.50, "AX": 14.00, "AY": 14.00,
    "AZ": 8.75, "BA": 13.50, "BB": 7.88, "BC": 13.63, "BD": 18.25,
    # 墳墓遷葬 (BF~BU)
    "BF": 10.13, "BG": 14.00, "BH": 11.63, "BI": 8.63,
    "BJ": 6.00, "BK": 6.00, "BL": 16.00, "BM": 12.00,
    "BN": 14.00, "BO": 6.00, "BP": 12.00, "BQ": 12.00,
    "BR": 12.00, "BS": 9.00, "BT": 13.00, "BU": 11.00,
}

# ==============================================================================
# 📚 【備援內建純文字資料庫】(優先讀取同資料夾 TXT 檔，找不到時才用下方內容)
# ==============================================================================
BUILTIN_RATING_DB_TXT = """
粉裝 | 外牆 | 水泥砂漿粉光 | 下級
粉裝 | 內牆 | 水泥砂漿粉光 | 下級
粉裝 | 天花板 | 三夾板噴漆 | 中級
粉裝 | 地板 | 水泥砂漿粉光 | 下級
粉裝 | 門窗 | 檜木門窗 | 上級
構造單價 | 磚造平房 | 第二層 | 下級 | 9770
"""

BUILTIN_ITEMS_DB_TXT = """
建築 | 鐵棚 | | 840 | ㎡ |
建築 | 地面補償費 | 水泥 | 420 | ㎡ | 非屬建築法
建築 | 磚造圍牆 | 1B磚厚 | 2520 | ㎡ |
建築 | 植物瓜棚 | 簡陋 | 240 | ㎡ | 非屬建築法
建築 | 搬遷獎勵金(30平方公尺以內者) | | 50000 | 式 |
人口 | 建築物部分拆除之人口暫行遷移費 | 二人 | 54420 | 戶 |
水利 | 水井(動力抽水) | 管徑16吋 | 3200 | M |
水利 | 塑膠排水閥(凡爾)遷移費 | 1.5吋 | 64 | 只 |
水利 | 開關箱(含內部設備)遷移費 | 30至60公分 | 3000 | 組 |
機械 | 拆除人工(技術工) | | 2200 | 工 |
"""

# ==============================================================================
# 🛡️ 【XLSM / XLSX 自動淨化轉換器 + 低記憶體串流載入】
# ==============================================================================
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

_SKIP_ZIP_PREFIXES = (
    "xl/vbaproject",
    "xl/ctrlprops/",
    "xl/activex/",
    "xl/drawings/",
    "xl/media/",
    "xl/embeddings/",
    "xl/printersettings/",
    "xl/externallinks/",
    "xl/comments",
    "xl/threadedcomments/",
    "customxml/",
)

_STRIP_WORKBOOK_TAGS = {"externalReferences", "extLst"}

_STRIP_SHEET_TAGS = {
    "drawing", "drawingHF", "legacyDrawing", "legacyDrawingHF", "picture",
    "controls", "oleObjects", "extLst", "conditionalFormatting",
    "dataValidations", "headerFooter", "pageSetup", "ignoredErrors",
    "smartTags", "customProperties",
}

_WORKBOOK_REL_STRIP_KWS = ("vbaproject", "externallink", "customxml")

_SHEET_REL_STRIP_KWS = (
    "drawing", "vmldrawing", "ctrlprop", "activex", "oleobject",
    "printersettings", "comments", "threadedcomment", "image",
    "customproperty", "externallink",
)

def _clean_xml_control_chars(xml_bytes):
    text = xml_bytes.decode("utf-8", errors="replace")
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)

def _sanitize_content_types(xml_bytes):
    text = _clean_xml_control_chars(xml_bytes)
    try:
        root = ET.fromstring(text)
        for child in list(root):
            part_name = child.attrib.get("PartName", "").lower().lstrip("/")
            if any(part_name.startswith(prefix) for prefix in _SKIP_ZIP_PREFIXES):
                root.remove(child)
                continue
            if part_name == "xl/workbook.xml":
                child.set(
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                )
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)
    except Exception:
        return text.encode("utf-8")

def _sanitize_rels(xml_bytes, strip_keywords):
    text = _clean_xml_control_chars(xml_bytes)
    try:
        root = ET.fromstring(text)
        for child in list(root):
            rel_type = child.attrib.get("Type", "").lower()
            rel_target = child.attrib.get("Target", "").lower()
            if any(keep in rel_type for keep in ("worksheet", "chartsheet", "sharedstrings", "styles", "theme")):
                continue
            if any(kw in rel_type or kw in rel_target for kw in strip_keywords):
                root.remove(child)
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)
    except Exception:
        return text.encode("utf-8")

def _sanitize_xml_tags(xml_bytes, strip_tags, strip_alt_content=False, strip_empty_cells=False):
    text = _clean_xml_control_chars(xml_bytes)
    try:
        root = ET.fromstring(text)
        removals = []
        for parent in root.iter():
            for child in list(parent):
                local = child.tag.split("}")[-1]
                if local in strip_tags:
                    removals.append((parent, child))
                elif strip_alt_content and local == "AlternateContent":
                    if any(desc.tag.split("}")[-1] in strip_tags for desc in child.iter()):
                        removals.append((parent, child))
        for parent, child in removals:
            try:
                parent.remove(child)
            except ValueError:
                pass

        if strip_empty_cells:
            for sheet_data in root.iter():
                if sheet_data.tag.split("}")[-1] == "sheetData":
                    empty_rows = []
                    for row_el in list(sheet_data):
                        if row_el.tag.split("}")[-1] != "row":
                            continue
                        empty_cells = [
                            c for c in list(row_el)
                            if c.tag.split("}")[-1] == "c" and len(c) == 0
                        ]
                        for c in empty_cells:
                            row_el.remove(c)
                        if len(row_el) == 0:
                            empty_rows.append(row_el)
                    for r_el in empty_rows:
                        sheet_data.remove(r_el)

        return ET.tostring(root, encoding="utf-8", xml_declaration=True)
    except Exception:
        return text.encode("utf-8")

def sanitize_excel_for_openpyxl(src_filepath):
    clean_filepath = src_filepath + "_sanitized.xlsx"
    with zipfile.ZipFile(src_filepath, "r") as zin, zipfile.ZipFile(
        clean_filepath, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            fname_lower = item.filename.lower()
            if any(fname_lower.startswith(prefix) for prefix in _SKIP_ZIP_PREFIXES):
                continue

            raw_bytes = zin.read(item.filename)
            if fname_lower == "[content_types].xml":
                out_bytes = _sanitize_content_types(raw_bytes)
            elif fname_lower == "xl/_rels/workbook.xml.rels":
                out_bytes = _sanitize_rels(raw_bytes, _WORKBOOK_REL_STRIP_KWS)
            elif fname_lower.startswith("xl/worksheets/_rels/") and fname_lower.endswith(".rels"):
                out_bytes = _sanitize_rels(raw_bytes, _SHEET_REL_STRIP_KWS)
            elif fname_lower == "xl/workbook.xml":
                out_bytes = _sanitize_xml_tags(raw_bytes, _STRIP_WORKBOOK_TAGS)
            elif fname_lower.startswith("xl/worksheets/") and fname_lower.endswith(".xml"):
                out_bytes = _sanitize_xml_tags(
                    raw_bytes, _STRIP_SHEET_TAGS, strip_alt_content=True, strip_empty_cells=True
                )
            elif fname_lower in ("xl/styles.xml", "xl/sharedstrings.xml"):
                out_bytes = _sanitize_xml_tags(raw_bytes, {"extLst"})
            else:
                out_bytes = raw_bytes

            zout.writestr(item.filename, out_bytes)
    return clean_filepath

class _CachedCell:
    __slots__ = ("value",)
    def __init__(self, value):
        self.value = value

_EMPTY_CELL = _CachedCell(None)

class _CachedSheet:
    __slots__ = ("_data", "max_row", "max_column")
    def __init__(self, data, max_row, max_column):
        self._data = data
        self.max_row = max_row
        self.max_column = max_column
    def cell(self, row, column):
        v = self._data.get((row, column))
        return _EMPTY_CELL if v is None else _CachedCell(v)

class _CachedWorkbook:
    def __init__(self, sheets_dict):
        self._sheets = sheets_dict
        self.sheetnames = list(sheets_dict.keys())
    def __getitem__(self, name):
        return self._sheets[name]
    def close(self):
        self._sheets.clear()

def load_cached_values_streaming(target_filepath):
    wb_ro = openpyxl.load_workbook(target_filepath, data_only=True, read_only=True)
    sheets_dict = {}
    try:
        for s_name in wb_ro.sheetnames:
            ws_ro = wb_ro[s_name]
            s_type = classify_sheet(s_name)
            max_r_cap = 200 if s_type == "skip" else 2000
            data = {}
            max_r = 0
            max_c = 0
            for r_idx, row_vals in enumerate(ws_ro.iter_rows(values_only=True), start=1):
                if r_idx > max_r_cap:
                    break
                for c_idx, val in enumerate(row_vals, start=1):
                    if val is not None and val != "":
                        data[(r_idx, c_idx)] = val
                        if r_idx > max_r:
                            max_r = r_idx
                        if c_idx > max_c:
                            max_c = c_idx
            sheets_dict[s_name] = _CachedSheet(data, max_r, max_c)
    finally:
        wb_ro.close()
        del wb_ro
        gc.collect()
    return _CachedWorkbook(sheets_dict)

def load_workbooks_safely(filepath):
    sanitized_filepath = None
    wb_data = None
    try:
        sanitized_filepath = sanitize_excel_for_openpyxl(filepath)
        wb_data = load_cached_values_streaming(sanitized_filepath)
        wb_formula = openpyxl.load_workbook(sanitized_filepath, data_only=False)
        return wb_data, wb_formula, sanitized_filepath
    except Exception as e:
        print(f"[自動淨化器降級] 改讀原始檔案，原因: {e}")
        if wb_data is not None:
            wb_data.close()
        if sanitized_filepath and os.path.exists(sanitized_filepath):
            try:
                os.remove(sanitized_filepath)
            except Exception:
                pass
        wb_data = load_cached_values_streaming(filepath)
        wb_formula = openpyxl.load_workbook(filepath, data_only=False)
        return wb_data, wb_formula, None

# ==============================================================================
# 📚 【台南清冊項目資料庫 & 評點表資料庫解析與比對引擎】
# ==============================================================================

def normalize_text(text):
    """正規化比對文字 (去換行、空白，統一全半形括號與常見符號)"""
    if text is None:
        return ""
    s = str(text)
    s = s.replace("\r", "").replace("\n", "").replace(" ", "").replace("\u3000", "")
    s = s.replace("（", "(").replace("）", ")").replace("，", ",").replace("－", "-").replace("＊", "*").replace("／", "/")
    s = s.replace("鋪", "舖").replace("臺", "台")
    return s.strip()

def normalize_unit(u):
    """正規化單位文字 (相容希臘字母 Μ、m²/㎡、m³/㎥)"""
    if u is None:
        return ""
    s = str(u).replace("\r", "").replace("\n", "").replace(" ", "").replace("\u3000", "").strip()
    s = s.replace("Μ", "M").replace("ｍ", "M").replace("Ｍ", "M")
    low = s.lower()
    if low in ("m2", "m²", "㎡"):
        return "㎡"
    if low in ("m3", "m³", "㎥"):
        return "㎥"
    return s.upper() if s.isascii() else s

def normalize_id_str(val):
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    try:
        d = Decimal(s)
        if (d % 1) == 0:
            return str(int(d))
    except Exception:
        pass
    return s

def normalize_dim_expr(val):
    """正規化尺寸計算式以便清冊 P 欄與評點表第 19 列比對"""
    if val is None:
        return ""
    s = str(val).replace("\r", "").replace("\n", "").replace(" ", "").replace("\u3000", "").strip()
    if s.startswith("="):
        s = s[1:].strip()
    s = s.replace("×", "*").replace("＊", "*").replace("÷", "/").replace("／", "/")
    s = s.replace("＋", "+").replace("－", "-").replace("（", "(").replace("）", ")")
    return s

def parse_height_decimal(val):
    """解析樓高數值 (支援 5.5、'5.5M'、'5.50公尺')"""
    if val is None or isinstance(val, (bool, datetime.date, datetime.datetime)):
        return None
    if isinstance(val, (int, float, Decimal)):
        try:
            return to_decimal(val)
        except Exception:
            return None
    s = str(val).replace("\r", "").replace("\n", "").strip()
    if not s:
        return None
    m = re.match(r'^([0-9]+(?:\.[0-9]+)?)\s*(?:[MmΜ]|公尺|米)?$', s)
    if m:
        try:
            return Decimal(m.group(1))
        except Exception:
            return None
    return None

def parse_tainan_rating_db(raw_text):
    """
    解析 tainan_rating_db.txt：
    - 粉裝 | 項目類別(外牆/內牆/天花板/地板/門窗) | 規格材質 | 標準級別(上級/中級/下級)
    - 構造單價 | 構造 | 樓層別(可空) | 總和級別 | 基準單價
    """
    finish_entries = []
    struct_price_entries = []
    for line in raw_text.splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        parts = [p.strip() for p in s.split("|")]
        if len(parts) < 4:
            continue
        kind = parts[0]
        if kind == "粉裝" and len(parts) >= 4:
            cat, material, grade = parts[1], parts[2], parts[3]
            if cat and material and grade:
                finish_entries.append({
                    "category": cat,
                    "material": material,
                    "grade": grade,
                })
        elif kind == "構造單價" and len(parts) >= 5:
            structure, floor, grade, price_s = parts[1], parts[2], parts[3], parts[4]
            if structure and grade and is_pure_number(price_s):
                struct_price_entries.append({
                    "structure": structure,
                    "floor": floor,
                    "grade": grade,
                    "base_price": to_decimal(price_s),
                })
    return {"finish": finish_entries, "struct_price": struct_price_entries}

def load_tainan_rating_db():
    if os.path.exists(RATING_DB_TXT_PATH):
        for enc in ("utf-8-sig", "utf-8", "cp950", "big5"):
            try:
                with open(RATING_DB_TXT_PATH, "r", encoding=enc) as f:
                    db = parse_tainan_rating_db(f.read())
                total = len(db["finish"]) + len(db["struct_price"])
                return db, f"tainan_rating_db.txt ({total} 筆)"
            except UnicodeDecodeError:
                continue
            except Exception:
                break
    db = parse_tainan_rating_db(BUILTIN_RATING_DB_TXT)
    total = len(db["finish"]) + len(db["struct_price"])
    return db, f"內建評點庫 ({total} 筆)"

def parse_tainan_items_db(raw_text):
    """
    解析 tainan_items_db.txt：
    種類(F欄) | 項目名稱(C欄) | 規格/構造(D欄,可空) | 標準單價(O欄,可空) | 標準單位(R欄,可空) | 應含備註(V欄,選填,;分隔)
    """
    entries = []
    for line in raw_text.splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        parts = [p.strip() for p in s.split("|")]
        if len(parts) < 5:
            continue
        kind = parts[0]
        name = parts[1]
        spec = parts[2]
        price_s = parts[3]
        unit = parts[4]
        remark_raw = parts[5] if len(parts) >= 6 else ""
        if not kind or not name:
            continue
        price_dec = to_decimal(price_s) if is_pure_number(price_s) else None
        remarks = [r.strip() for r in remark_raw.split(";") if r.strip()]
        entries.append({
            "kind": kind,
            "name": name,
            "spec": spec,
            "price": price_dec,
            "unit": unit,
            "remarks": remarks,
        })
    return entries

def load_tainan_items_db():
    if os.path.exists(ITEMS_DB_TXT_PATH):
        for enc in ("utf-8-sig", "utf-8", "cp950", "big5"):
            try:
                with open(ITEMS_DB_TXT_PATH, "r", encoding=enc) as f:
                    entries = parse_tainan_items_db(f.read())
                return entries, f"tainan_items_db.txt ({len(entries)} 筆)"
            except UnicodeDecodeError:
                continue
            except Exception:
                break
    entries = parse_tainan_items_db(BUILTIN_ITEMS_DB_TXT)
    return entries, f"內建清冊庫 ({len(entries)} 筆)"

def match_rating_finish_entry(category, material_val, finish_entries):
    norm_cat = normalize_text(category)
    norm_mat = normalize_text(material_val)
    if not norm_mat:
        return None
    for entry in finish_entries:
        if normalize_text(entry["category"]) == norm_cat and normalize_text(entry["material"]) == norm_mat:
            return entry
    return None

def match_rating_struct_price_entry(structure_val, floor_val, grade_val, struct_entries):
    norm_s = normalize_text(structure_val)
    norm_f = normalize_text(floor_val)
    norm_g = normalize_text(grade_val)
    if not norm_s or not norm_g:
        return None
    best = None
    best_prio = -1
    for entry in struct_entries:
        if normalize_text(entry["structure"]) != norm_s or normalize_text(entry["grade"]) != norm_g:
            continue
        e_floor = normalize_text(entry["floor"])
        if e_floor and e_floor != norm_f:
            continue
        prio = 2 if e_floor else 1
        if prio > best_prio:
            best_prio = prio
            best = entry
    return best

def match_summary_item_entry(kind_val, name_val, spec_val, items_entries):
    """依清冊 F 欄種類篩選，優先精確比對 (項目+規格)，其次比對規格留空之通用項目"""
    norm_k = normalize_text(kind_val)
    norm_n = normalize_text(name_val)
    norm_sp = normalize_text(spec_val)
    if not norm_k or not norm_n:
        return None

    best = None
    best_prio = -1
    for entry in items_entries:
        if normalize_text(entry["kind"]) != norm_k:
            continue
        if normalize_text(entry["name"]) != norm_n:
            continue
        e_sp = normalize_text(entry["spec"])
        if e_sp == norm_sp:
            return entry  # 完全命中 (含規格皆空白或皆相符)
        if e_sp == "" and norm_sp != "":
            if 1 > best_prio:
                best_prio = 1
                best = entry
    return best

# ==============================================================================
# 🔧 【核心數值、Decimal 四捨五入與算式驗算工具】
# ==============================================================================

def to_decimal(val):
    if isinstance(val, Decimal):
        return val
    if isinstance(val, bool) or val is None:
        raise ValueError("非數值")
    if isinstance(val, int):
        return Decimal(val)
    if isinstance(val, float):
        return Decimal(f"{val:.15g}")
    s = str(val).replace(',', '').strip()
    return Decimal(s)

def custom_round(value, ndigits=0):
    d = value if isinstance(value, Decimal) else to_decimal(value)
    if ndigits <= 0:
        return int(d.quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    q = Decimal('1').scaleb(-ndigits)
    return float(d.quantize(q, rounding=ROUND_HALF_UP))

def is_pure_number(val):
    if val is None or isinstance(val, (bool, datetime.date, datetime.datetime)):
        return False
    if isinstance(val, (int, float, Decimal)):
        return not (isinstance(val, float) and math.isnan(val))
    try:
        s = str(val).replace(',', '').strip()
        if s == "":
            return False
        Decimal(s)
        return True
    except Exception:
        return False

def has_decimal_point(val):
    if val is None or isinstance(val, (bool, int, datetime.date, datetime.datetime)):
        return False
    if isinstance(val, (float, Decimal)):
        try:
            return (to_decimal(val) % Decimal('1')) != 0
        except Exception:
            return False
    s = str(val).strip()
    if not s:
        return False
    if is_pure_number(s):
        try:
            return (to_decimal(s) % Decimal('1')) != 0
        except Exception:
            return False
    return bool(re.search(r'\d+\.\d+', s))

def has_cubic_meter(val):
    if val is None or isinstance(val, (bool, int, float, Decimal, datetime.date, datetime.datetime)):
        return False
    s = str(val)
    return ("㎥" in s) or ("m³" in s.lower()) or ("立方公尺" in s)

def get_cell_value_safe(ws, row, col, merged_ranges):
    for mr in merged_ranges:
        min_col, min_row, max_mr_col, mr_max_row = mr.bounds
        if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
            return ws.cell(row=min_row, column=min_col).value
    return ws.cell(row=row, column=col).value

def add_cell_error(errors_dict, row, col, msg, merged_ranges):
    target_r, target_c = row, col
    for mr in merged_ranges:
        min_col, min_row, max_mr_col, mr_max_row = mr.bounds
        if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
            target_r, target_c = min_row, min_col
            break
    errors_dict.setdefault((target_r, target_c), []).append(msg)

_ALLOWED_BINOPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}
_ALLOWED_UNARYOPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}

def _safe_eval_node(node):
    if isinstance(node, ast.Expression):
        return _safe_eval_node(node.body)
    elif isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
        return to_decimal(node.value)
    elif isinstance(node, ast.BinOp) and type(node.op) in _ALLOWED_BINOPS:
        left = _safe_eval_node(node.left)
        right = _safe_eval_node(node.right)
        if isinstance(node.op, ast.Div) and abs(right) < Decimal('1e-12'):
            raise ZeroDivisionError("除數不可為 0")
        return _ALLOWED_BINOPS[type(node.op)](left, right)
    elif isinstance(node, ast.UnaryOp) and type(node.op) in _ALLOWED_UNARYOPS:
        return _ALLOWED_UNARYOPS[type(node.op)](_safe_eval_node(node.operand))
    else:
        raise ValueError("包含不合法的運算結構")

def eval_math_expr_with_pct(expr_str):
    """安全計算含百分比之算式 (例如 9770+(5.5-3)/3*60%*9770)，回傳 Decimal 或 None"""
    if expr_str is None:
        return None
    s = normalize_dim_expr(expr_str)
    if not s or not re.fullmatch(r"[0-9\.\+\-\*\/\(\)%]+", s):
        return None
    s_conv = re.sub(r'(\d+(?:\.\d+)?)%', r'(\1/100)', s)
    try:
        tree = ast.parse(s_conv, mode='eval')
        return _safe_eval_node(tree)
    except Exception:
        return None

def validate_and_eval_dimension_text(raw_val):
    if raw_val is None or isinstance(raw_val, (bool, int, float, Decimal)):
        return True, None, ""
    expr = str(raw_val).strip()
    if not expr or expr.startswith("="):
        return True, None, ""
    if not (re.search(r'\d', expr) and re.search(r'[\+\-\*\/×÷＋－＊／]', expr)):
        return True, None, ""
    if re.search(r'[A-Za-z\u4e00-\u9fff]', expr):
        return True, None, ""
    if re.match(r'^\d{2,4}[-/]\d{1,2}[-/]\d{1,2}$', expr):
        return True, None, ""
    if re.match(r'^\d+-\d+$', expr):
        return True, None, ""

    compact = re.sub(r'\s+', '', expr)
    fullwidth_match = re.findall(r'[×÷＋－＊／（）]', compact)
    if fullwidth_match:
        return False, None, f"計算式包含全形符號 ({''.join(set(fullwidth_match))})，請改為半形"
    if re.search(r'[^0-9\.\+\-\*\/\(\)%]', compact):
        return True, None, ""
    dup_op = re.search(r'[\+\-\*\/]{2,}', compact)
    if dup_op:
        return False, None, f"計算式不合理：出現連續運算符號 ({dup_op.group()})"
    if re.match(r'^[\+\*\/]', compact):
        return False, None, f"計算式不合理：開頭不可為運算符號 ({compact[0]})"
    if re.search(r'[\+\-\*\/]$', compact):
        return False, None, f"計算式不合理：運算符號 ({compact[-1]}) 後方缺少數字"

    depth = 0
    for ch in compact:
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
            if depth < 0:
                return False, None, "計算式不合理：括號不成對"
    if depth != 0:
        return False, None, "計算式不合理：左右括號不成對"

    compact_eval = re.sub(r'(\d+(?:\.\d+)?)%', r'(\1/100)', compact)
    try:
        tree = ast.parse(compact_eval, mode='eval')
        val = _safe_eval_node(tree)
        return True, val, ""
    except ZeroDivisionError:
        return False, None, "計算式不合理：除數不可為 0"
    except Exception:
        return False, None, "計算式語法無法解析"

def verify_generic_excel_formula(wb_data, ws_data, formula_str, cached_val, merged_ranges, sheet_merges_cache):
    if not isinstance(formula_str, str):
        return False, "", "", ""
    f_clean = formula_str.strip()
    if not f_clean.startswith("="):
        return False, "", "", ""

    body = f_clean[1:].strip()

    # 1. 跨工作表直接參照：='工作表名'!$A$1
    cross_m = re.match(r"^(?:'([^']+)'|([^'!+\-*/\(\)\s]+))!\$?([A-Za-z]+)\$?(\d+)$", body)
    if cross_m:
        target_sheet = cross_m.group(1) or cross_m.group(2)
        t_col_str, t_row_str = cross_m.group(3), cross_m.group(4)
        if target_sheet in wb_data.sheetnames:
            ws_target = wb_data[target_sheet]
            t_merges = sheet_merges_cache.get(target_sheet, [])
            t_col = openpyxl.utils.column_index_from_string(t_col_str.upper())
            t_row = int(t_row_str)
            src_val = get_cell_value_safe(ws_target, t_row, t_col, t_merges)

            if is_pure_number(src_val):
                src_dec = to_decimal(src_val)
                if not is_pure_number(cached_val):
                    return True, f"{src_dec:,}", f"跨表連結「{target_sheet}!{t_col_str}{t_row}」值為 {src_dec:,}，但本格為空或非數字", f"跨表連結 ({target_sheet}!{t_col_str}{t_row})"
                if abs(to_decimal(cached_val) - src_dec) > Decimal("0.01"):
                    return True, f"{src_dec:,}", f"與來源表「{target_sheet}!{t_col_str}{t_row}」({src_dec:,}) 不符", f"跨表連結 ({target_sheet}!{t_col_str}{t_row})"
            elif src_val is not None and str(src_val).strip() != "":
                src_s = str(src_val).strip()
                cur_s = str(cached_val or "").strip()
                if cur_s != src_s:
                    return True, src_s, f"與來源表「{target_sheet}!{t_col_str}{t_row}」文字「{src_s}」不符", f"跨表連結 ({target_sheet}!{t_col_str}{t_row})"
        return False, "", "", ""

    # 2. 外層 ROUND(..., n) 或直接 SUM(...)
    round_ndigits = None
    inner = body
    round_m = re.match(r"^ROUND\((.+),\s*(-?\d+)\)$", body, flags=re.IGNORECASE)
    if round_m:
        inner = round_m.group(1).strip()
        round_ndigits = int(round_m.group(2))

    # 2-A. =SUM(A1:A10)
    sum_m = re.match(r"^SUM\(\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)\)$", inner, flags=re.IGNORECASE)
    if sum_m:
        c1 = openpyxl.utils.column_index_from_string(sum_m.group(1).upper())
        r1 = int(sum_m.group(2))
        c2 = openpyxl.utils.column_index_from_string(sum_m.group(3).upper())
        r2 = int(sum_m.group(4))
        total = Decimal('0')
        for rr in range(min(r1, r2), max(r1, r2) + 1):
            for cc in range(min(c1, c2), max(c1, c2) + 1):
                v = ws_data.cell(row=rr, column=cc).value
                if is_pure_number(v):
                    total += to_decimal(v)
        expected = to_decimal(custom_round(total, round_ndigits)) if round_ndigits is not None else total
        tol = Decimal("0.01") if round_ndigits is None or round_ndigits > 0 else Decimal("0.1")
        if is_pure_number(cached_val):
            actual = to_decimal(cached_val)
            if abs(actual - expected) > tol:
                exp_disp = f"{expected:,.2f}" if (expected % 1) != 0 else f"{int(expected):,}"
                return True, exp_disp, f"加總公式 {f_clean} 重算結果為 {exp_disp}，與目前數值不符", f"加總驗算 ({f_clean})"
        return False, "", "", ""

    # 2-B. 純同表儲存格四則運算
    if "!" not in inner and re.fullmatch(r"[A-Za-z0-9\$\.\+\-\*\/\(\)\s]+", inner):
        if re.search(r"[A-Za-z]+\s*\(", inner):
            return False, "", "", ""
        cell_refs = list(re.finditer(r"\$?([A-Za-z]+)\$?(\d+)", inner))
        if not cell_refs:
            return False, "", "", ""

        replaced = inner
        try:
            for m in reversed(cell_refs):
                c_idx = openpyxl.utils.column_index_from_string(m.group(1).upper())
                r_idx = int(m.group(2))
                ref_v = get_cell_value_safe(ws_data, r_idx, c_idx, merged_ranges)
                if ref_v is None or str(ref_v).strip() == "":
                    num_s = "0"
                elif is_pure_number(ref_v):
                    num_s = str(to_decimal(ref_v))
                else:
                    return False, "", "", ""
                replaced = replaced[:m.start()] + f"({num_s})" + replaced[m.end():]

            tree = ast.parse(replaced, mode='eval')
            calc_val = _safe_eval_node(tree)
            expected = to_decimal(custom_round(calc_val, round_ndigits)) if round_ndigits is not None else calc_val
            tol = Decimal("0.05") if round_ndigits is None else (Decimal("0.005") if round_ndigits >= 2 else Decimal("0.1"))
            if is_pure_number(cached_val):
                actual = to_decimal(cached_val)
                if abs(actual - expected) > tol:
                    exp_disp = f"{expected:,.2f}" if (expected % 1) != 0 else f"{int(expected):,}"
                    return True, exp_disp, f"公式 {f_clean} 重算約為 {exp_disp}，與目前快取數值不符", f"公式驗算 ({f_clean})"
        except Exception:
            return False, "", "", ""

    return False, "", "", ""

# ==============================================================================
# 🧭 【工作表分類、配對、多段列印範圍與預掃描跨表比對】
# ==============================================================================

def classify_sheet(sheet_name):
    s = str(sheet_name or "").strip()
    s_lower = s.lower()
    if s in TAINAN_RULES["skip_exact_names"]:
        return "skip"
    if any(kw.lower() in s_lower for kw in TAINAN_RULES["skip_keywords"]):
        return "skip"
    if any(kw in s for kw in TAINAN_RULES["rating_keywords"]):
        return "rating"
    if any(kw in s for kw in TAINAN_RULES["survey_keywords"]):
        return "survey"
    return "summary"

def find_matching_rating_sheet(summary_name, owner_name, rating_sheet_names):
    """尋找清冊對應之建物評點表"""
    s_clean = str(summary_name or "").strip()
    o_clean = str(owner_name or "").strip()

    exact = f"{s_clean}建物評點表"
    if exact in rating_sheet_names:
        return exact
    if s_clean:
        for r_name in rating_sheet_names:
            if s_clean in r_name:
                return r_name
    if o_clean and len(o_clean) >= 2:
        for r_name in rating_sheet_names:
            if o_clean in r_name:
                return r_name
    if len(rating_sheet_names) == 1:
        return rating_sheet_names[0]
    return None

def _split_print_area_segments(print_area):
    if not print_area:
        return []
    if isinstance(print_area, (list, tuple)):
        raw_list = [str(a) for a in print_area if a]
    else:
        raw_list = [str(print_area)]

    segments = []
    for raw in raw_list:
        buf = []
        in_quotes = False
        for ch in raw:
            if ch == "'":
                in_quotes = not in_quotes
                buf.append(ch)
            elif ch == "," and not in_quotes:
                seg = "".join(buf).strip()
                if seg:
                    segments.append(seg)
                buf = []
            else:
                buf.append(ch)
        seg = "".join(buf).strip()
        if seg:
            segments.append(seg)
    return segments

def parse_print_area_rects(print_area, fallback_max_row):
    rects = []
    for seg in _split_print_area_segments(print_area):
        ref = seg.split("!")[-1].replace("$", "").strip()
        m = re.match(r"^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$", ref)
        if m:
            c1 = openpyxl.utils.column_index_from_string(m.group(1).upper())
            r1 = int(m.group(2))
            c2 = openpyxl.utils.column_index_from_string(m.group(3).upper()) if m.group(3) else c1
            r2 = int(m.group(4)) if m.group(4) else r1
            rects.append((min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)))
            continue
        m_col = re.match(r"^([A-Za-z]+):([A-Za-z]+)$", ref)
        if m_col:
            c1 = openpyxl.utils.column_index_from_string(m_col.group(1).upper())
            c2 = openpyxl.utils.column_index_from_string(m_col.group(2).upper())
            rects.append((min(c1, c2), 1, max(c1, c2), max(fallback_max_row, 1)))
    return rects

def get_hidden_cols(ws_formula):
    hidden = set()
    for key, dim in ws_formula.column_dimensions.items():
        if not dim.hidden:
            continue
        try:
            start_c = dim.min if dim.min is not None else openpyxl.utils.column_index_from_string(str(key))
            end_c = dim.max if dim.max is not None else start_c
            for c_idx in range(start_c, end_c + 1):
                hidden.add(c_idx)
        except Exception:
            continue
    return hidden

def resolve_section_ranges(section_defs, pa_rects, ws_data_max_row, hidden_cols):
    resolved = []
    default_max_r = TAINAN_RULES["default_max_row"]
    exclude_hidden = TAINAN_RULES["exclude_excel_hidden_cols"]
    has_any_excess = False

    for sec in section_defs:
        s_min_c = openpyxl.utils.column_index_from_string(sec["start_col"].upper())
        s_max_c = openpyxl.utils.column_index_from_string(sec["end_col"].upper())
        req_pa = sec.get("require_print_area", False)
        min_r_floor = sec.get("min_row_floor", 1)

        if pa_rects:
            row_set = set()
            col_set = set()
            for (rc1, rr1, rc2, rr2) in pa_rects:
                ov_c1 = max(rc1, s_min_c)
                ov_c2 = min(rc2, s_max_c)
                if ov_c1 <= ov_c2:
                    ov_r1 = max(rr1, min_r_floor)
                    if ov_r1 <= rr2:
                        col_set.update(range(ov_c1, ov_c2 + 1))
                        row_set.update(range(ov_r1, rr2 + 1))

            if not row_set or not col_set:
                continue

            vis_cols = sorted(col_set)
            rows_list = sorted(row_set)
        else:
            if req_pa:
                continue
            max_r = min(max(ws_data_max_row, min_r_floor), default_max_r)
            if ws_data_max_row > default_max_r:
                has_any_excess = True
            vis_cols = list(range(s_min_c, s_max_c + 1))
            rows_list = list(range(min_r_floor, max_r + 1))

        explicit_excl = {
            openpyxl.utils.column_index_from_string(c.upper())
            for c in sec.get("exclude_cols", ())
        }
        if explicit_excl:
            vis_cols = [c for c in vis_cols if c not in explicit_excl]

        if exclude_hidden:
            filtered_cols = [c for c in vis_cols if c not in hidden_cols]
            if filtered_cols:
                vis_cols = filtered_cols

        if vis_cols and rows_list:
            resolved.append({
                "title": sec["title"],
                "start_col_letter": sec["start_col"].upper(),
                "end_col_letter": sec["end_col"].upper(),
                "visible_cols": vis_cols,
                "rows": rows_list,
                "min_row_floor": min_r_floor,
            })

    return resolved, has_any_excess

def extract_rating_t_ab_blocks(ws_r_data, ws_r_formula, r_merges):
    """預先萃取評點表 U~AB 欄四棟建物之標示資料 (供與清冊 F 欄=房屋跨表核對)"""
    blocks = []
    for idx, (l_col, r_col) in enumerate(RATING_BUILDING_COL_PAIRS):
        l_let = openpyxl.utils.get_column_letter(l_col)
        r_let = openpyxl.utils.get_column_letter(r_col)

        id_raw = get_cell_value_safe(ws_r_data, 5, l_col, r_merges)
        struct_raw = get_cell_value_safe(ws_r_data, 5, r_col, r_merges)
        floor_raw = get_cell_value_safe(ws_r_data, 7, l_col, r_merges)
        usage_raw = get_cell_value_safe(ws_r_data, 8, l_col, r_merges)
        height_raw = get_cell_value_safe(ws_r_data, 14, r_col, r_merges)
        calc_raw = get_cell_value_safe(ws_r_data, 15, r_col, r_merges)
        grade_raw = get_cell_value_safe(ws_r_data, 16, l_col, r_merges)
        price_14_raw = get_cell_value_safe(ws_r_data, 14, l_col, r_merges)
        price_17_raw = get_cell_value_safe(ws_r_data, 17, l_col, r_merges)

        # 第 19 列 KEY建物尺寸 (可能位於列印範圍外，直接讀取 V19/X19/Z19/AB19)
        dim_raw = get_cell_value_safe(ws_r_data, 19, r_col, r_merges)
        if dim_raw is None or str(dim_raw).strip() == "":
            dim_raw = get_cell_value_safe(ws_r_formula, 19, r_col, r_merges)
        if dim_raw is None or str(dim_raw).strip() == "":
            dim_raw = get_cell_value_safe(ws_r_data, 19, l_col, r_merges)

        has_any = any(
            v is not None and str(v).strip() != ""
            for v in (id_raw, struct_raw, floor_raw, usage_raw, height_raw, grade_raw, price_17_raw, dim_raw)
        )
        blocks.append({
            "idx": idx,
            "l_col": l_col,
            "r_col": r_col,
            "l_let": l_let,
            "r_let": r_let,
            "has_any": has_any,
            "id_str": normalize_id_str(id_raw),
            "structure": str(struct_raw or "").replace("\r", "").replace("\n", "").strip(),
            "floor": str(floor_raw or "").replace("\r", "").replace("\n", "").strip(),
            "usage": str(usage_raw or "").replace("\r", "").replace("\n", "").strip(),
            "grade": str(grade_raw or "").replace("\r", "").replace("\n", "").strip(),
            "height_raw": str(height_raw or "").replace("\r", "").replace("\n", "").strip(),
            "height_dec": parse_height_decimal(height_raw),
            "calc_raw": str(calc_raw or "").replace("\r", "").replace("\n", "").strip(),
            "price_14": to_decimal(price_14_raw) if is_pure_number(price_14_raw) else None,
            "price_17": to_decimal(price_17_raw) if is_pure_number(price_17_raw) else None,
            "dim_raw": str(dim_raw or "").replace("\r", "").replace("\n", "").strip(),
        })
    return blocks

def run_house_cross_sheet_checks(
    active_sheets, wb_data, wb_formula, sheet_merges_cache, rating_blocks_by_sheet
):
    """
    預先執行「清冊 (F欄=房屋) ⇔ 對應評點表 (U~AB 欄)」雙向跨表比對：
    核對構造(C/V5)、樓層(D/U7)、用途(E/U8)、等級(L/U16)、樓高(M/V14)、尺寸(P/V19) 及單價(O/U17)。
    """
    summary_cross_errors = {}    # {summary_sheet: {(row, col): [msgs]}}
    summary_cross_corrs = {}     # {summary_sheet: [corr_dicts]}
    rating_cross_errors = {}     # {rating_sheet: {(row, col): [msgs]}}
    rating_cross_corrs = {}      # {rating_sheet: [corr_dicts]}
    summary_matched_rating = {}  # {summary_sheet: matched_rating_name}

    rating_sheet_names = [s for s, t in active_sheets if t == "rating"]
    start_row = TAINAN_RULES["summary_data_start_row"]

    for s_name, s_type in active_sheets:
        if s_type != "summary":
            continue
        ws_s_data = wb_data[s_name]
        ws_s_formula = wb_formula[s_name]
        s_merges = sheet_merges_cache.get(s_name, [])

        c3_owner = str(get_cell_value_safe(ws_s_data, 3, 3, s_merges) or "").strip()
        matched_r = find_matching_rating_sheet(s_name, c3_owner, rating_sheet_names)
        summary_matched_rating[s_name] = matched_r

        pa_rects = parse_print_area_rects(ws_s_formula.print_area, fallback_max_row=ws_s_data.max_row)
        max_r = max((r[3] for r in pa_rects), default=min(ws_s_data.max_row, TAINAN_RULES["default_max_row"]))

        house_seq_idx = 0
        for r in range(start_row, max_r + 1):
            f_kind = normalize_text(get_cell_value_safe(ws_s_data, r, 6, s_merges))
            if f_kind != "房屋":
                continue

            b_id = normalize_id_str(get_cell_value_safe(ws_s_data, r, 2, s_merges))
            c_struct = str(get_cell_value_safe(ws_s_data, r, 3, s_merges) or "").replace("\r", "").replace("\n", "").strip()
            d_floor = str(get_cell_value_safe(ws_s_data, r, 4, s_merges) or "").replace("\r", "").replace("\n", "").strip()
            e_usage = str(get_cell_value_safe(ws_s_data, r, 5, s_merges) or "").replace("\r", "").replace("\n", "").strip()
            l_grade = str(get_cell_value_safe(ws_s_data, r, 12, s_merges) or "").replace("\r", "").replace("\n", "").strip()
            m_height_raw = get_cell_value_safe(ws_s_data, r, 13, s_merges)
            m_height_dec = parse_height_decimal(m_height_raw)
            m_height_str = str(m_height_raw or "").strip()
            o_price_raw = get_cell_value_safe(ws_s_data, r, 15, s_merges)
            o_price_dec = to_decimal(o_price_raw) if is_pure_number(o_price_raw) else None
            p_dim_raw = get_cell_value_safe(ws_s_data, r, 16, s_merges)
            if p_dim_raw is None or str(p_dim_raw).strip() == "":
                p_dim_raw = get_cell_value_safe(ws_s_formula, r, 16, s_merges)
            p_dim_str = str(p_dim_raw or "").replace("\r", "").replace("\n", "").strip()

            s_errs = summary_cross_errors.setdefault(s_name, {})
            s_corrs = summary_cross_corrs.setdefault(s_name, [])

            if not matched_r or matched_r not in rating_blocks_by_sheet:
                add_cell_error(s_errs, r, 3, f"F{r}種類為「房屋」，但找不到對應之建物評點表", s_merges)
                house_seq_idx += 1
                continue

            r_blocks = rating_blocks_by_sheet[matched_r]
            r_merges = sheet_merges_cache.get(matched_r, [])
            r_errs = rating_cross_errors.setdefault(matched_r, {})
            r_corrs = rating_cross_corrs.setdefault(matched_r, [])

            # 優先以項次編號配對，否則依序對應第 1~4 棟
            blk = None
            if b_id:
                for cand in r_blocks:
                    if cand["id_str"] == b_id:
                        blk = cand
                        break
            if blk is None and house_seq_idx < len(r_blocks):
                blk = r_blocks[house_seq_idx]
            house_seq_idx += 1

            if blk is None or not blk["has_any"]:
                add_cell_error(s_errs, r, 3, f"F{r}種類為「房屋」，但「{matched_r}」U~AB 欄查無對應建物標示紀錄", s_merges)
                continue

            l_col, r_col = blk["l_col"], blk["r_col"]
            l_let, r_let = blk["l_let"], blk["r_let"]

            def _record_pair_mismatch(s_col, s_coord, r_row, r_target_col, r_coord, label, s_disp, r_disp):
                add_cell_error(
                    s_errs, r, s_col,
                    f"{label}與「{matched_r}」{r_coord} ({r_disp or '空白'}) 不符",
                    s_merges
                )
                s_corrs.append({
                    "section": "發價清冊",
                    "row": r,
                    "coord": s_coord,
                    "type": f"房屋跨表核對{label} ({matched_r} {r_coord})",
                    "original": s_disp or "(空白)",
                    "correct": r_disp or "(空白)",
                })
                add_cell_error(
                    r_errs, r_row, r_target_col,
                    f"{label}與清冊「{s_name}」{s_coord} ({s_disp or '空白'}) 不符",
                    r_merges
                )
                r_corrs.append({
                    "section": "建物標示調查紀錄",
                    "row": r_row,
                    "coord": r_coord,
                    "type": f"房屋跨表核對{label} ({s_name} {s_coord})",
                    "original": r_disp or "(空白)",
                    "correct": s_disp or "(空白)",
                })

            # 1. 構造：清冊 C 欄 vs 評點表 V5/X5/Z5/AB5
            if normalize_text(c_struct) != normalize_text(blk["structure"]):
                _record_pair_mismatch(3, f"C{r}", 5, r_col, f"{r_let}5", "構造", c_struct, blk["structure"])

            # 2. 樓層：清冊 D 欄 vs 評點表 U7/W7/Y7/AA7
            if normalize_text(d_floor) != normalize_text(blk["floor"]):
                _record_pair_mismatch(4, f"D{r}", 7, l_col, f"{l_let}7", "樓層", d_floor, blk["floor"])

            # 3. 用途：清冊 E 欄 vs 評點表 U8/W8/Y8/AA8
            if normalize_text(e_usage) != normalize_text(blk["usage"]):
                _record_pair_mismatch(5, f"E{r}", 8, l_col, f"{l_let}8", "用途", e_usage, blk["usage"])

            # 4. 等級：清冊 L 欄 vs 評點表 U16/W16/Y16/AA16
            if normalize_text(l_grade) != normalize_text(blk["grade"]):
                _record_pair_mismatch(12, f"L{r}", 16, l_col, f"{l_let}16", "等級", l_grade, blk["grade"])

            # 5. 樓高：清冊 M 欄 vs 評點表 V14/X14/Z14/AB14
            height_mismatch = False
            if m_height_dec is not None and blk["height_dec"] is not None:
                if abs(m_height_dec - blk["height_dec"]) > Decimal("0.001"):
                    height_mismatch = True
            elif normalize_text(m_height_str) != normalize_text(blk["height_raw"]):
                height_mismatch = True
            if height_mismatch:
                _record_pair_mismatch(13, f"M{r}", 14, r_col, f"{r_let}14", "樓高", m_height_str, blk["height_raw"])

            # 6. 尺寸：清冊 P 欄 vs 評點表 V19/X19/Z19/AB19 (KEY建物尺寸)
            p_norm = normalize_dim_expr(p_dim_str)
            r19_norm = normalize_dim_expr(blk["dim_raw"])
            dim_mismatch = False
            if p_norm != r19_norm:
                if is_pure_number(p_norm) and is_pure_number(r19_norm):
                    if abs(to_decimal(p_norm) - to_decimal(r19_norm)) > Decimal("0.001"):
                        dim_mismatch = True
                else:
                    dim_mismatch = True
            if dim_mismatch:
                _record_pair_mismatch(16, f"P{r}", 19, r_col, f"{r_let}19", "尺寸", p_dim_str, blk["dim_raw"])

            # 7. 單價：清冊 O 欄 vs 評點表 U17/W17/Y17/AA17 (當評點表有單價時同步核對)
            if blk["price_17"] is not None:
                if o_price_dec is None or abs(o_price_dec - blk["price_17"]) > Decimal("0.5"):
                    _record_pair_mismatch(
                        15, f"O{r}", 17, l_col, f"{l_let}17", "單價",
                        f"{o_price_dec:,.0f}" if o_price_dec is not None else "(空)",
                        f"{blk['price_17']:,.0f}"
                    )

    return summary_cross_errors, summary_cross_corrs, rating_cross_errors, rating_cross_corrs, summary_matched_rating

def check_column_widths(ws_formula, visible_cols, preset_widths):
    offset = TAINAN_RULES["col_width_xml_offset"]
    tol = TAINAN_RULES["col_width_tolerance"]
    enabled = TAINAN_RULES["enable_col_width_check"] and bool(preset_widths)

    default_xml_w = ws_formula.sheet_format.defaultColWidth
    default_xml_w = float(default_xml_w) if default_xml_w is not None else (8.38 + offset)
    raw_xml_widths = {c: default_xml_w for c in visible_cols}

    for key, dim in ws_formula.column_dimensions.items():
        if dim.width is None:
            continue
        try:
            start_c = dim.min if dim.min is not None else openpyxl.utils.column_index_from_string(str(key))
            end_c = dim.max if dim.max is not None else start_c
        except Exception:
            continue
        for c_idx in range(start_c, end_c + 1):
            if c_idx in raw_xml_widths:
                raw_xml_widths[c_idx] = float(dim.width)

    col_width_status = {}
    col_width_error_list = []
    col_width_inspector = []

    for c_idx in visible_cols:
        col_letter = openpyxl.utils.get_column_letter(c_idx)
        raw_w = round(raw_xml_widths[c_idx], 2)
        est_display_w = round(max(0.0, raw_xml_widths[c_idx] - offset), 2)
        preset_w = preset_widths.get(col_letter)

        is_err = False
        err_msg = ""
        if enabled and preset_w is not None:
            if abs(est_display_w - preset_w) > tol:
                is_err = True
                err_msg = f"{col_letter}欄寬度不符，標準應為 {preset_w:.2f} (目前約 {est_display_w:.2f})"
                col_width_error_list.append({
                    "col": col_letter,
                    "actual": f"{est_display_w:.2f}",
                    "raw_xml": f"{raw_w:.2f}",
                    "preset": f"{preset_w:.2f}",
                    "diff": f"{(est_display_w - preset_w):+.2f}",
                    "msg": err_msg
                })

        col_width_status[c_idx] = {
            "is_error": is_err,
            "est_display": f"{est_display_w:.2f}",
            "raw_xml": f"{raw_w:.2f}",
            "preset": f"{preset_w:.2f}" if preset_w is not None else "未設定",
            "error": err_msg
        }
        col_width_inspector.append({
            "col": col_letter,
            "est_display": f"{est_display_w:.2f}",
            "raw_xml": f"{raw_w:.2f}",
            "preset": f"{preset_w:.2f}" if preset_w is not None else "未設定",
            "is_error": is_err
        })

    return col_width_status, col_width_error_list, col_width_inspector

def format_cell_display(val):
    if val is None:
        return ""
    if isinstance(val, (datetime.date, datetime.datetime)):
        return val.strftime("%Y/%m/%d")
    if isinstance(val, (int, float, Decimal)) and not isinstance(val, bool):
        try:
            d = to_decimal(val)
            if (d % 1) == 0:
                s = f"{int(d):,}" if abs(d) >= 1000 else str(int(d))
            else:
                s = f"{float(d):g}"
        except Exception:
            s = str(val)
    else:
        s = str(val).replace('\n', ' ').strip()
    return s[:9] + '..' if len(s) > 9 else s

# ==============================================================================
# 🎨 【前端 HTML 模板】
# ==============================================================================
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh-TW">
<head>
    <meta charset="UTF-8">
    <title>台南水利清冊／評點表／各式調查表 - 智能視覺化校對系統</title>
    <style>
        body { font-family: '微軟正黑體', sans-serif; background-color: #f4f7f6; margin: 0; padding: 14px 16px; color: #333; scroll-behavior: smooth; }
        .header-title { text-align: center; color: #2c3e50; margin: 4px 0 16px 0; font-size: 22px; }

        .layout-container { display: flex; gap: 16px; max-width: 98%; width: 100%; margin: auto; align-items: flex-start; }
        .main-content { flex: 1; background: #fff; padding: 22px 24px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.05); position: relative; min-width: 0; }
        .upload-box { border: 2px dashed #3498db; padding: 22px; text-align: center; border-radius: 10px; margin-bottom: 18px; background: #f8fbff; transition: 0.3s; }
        
        /* 載入動畫 */
        #loadingOverlay { display: none; text-align: center; padding: 40px 20px; }
        .spinner { border: 6px solid #f3f3f3; border-top: 6px solid #3498db; border-radius: 50%; width: 50px; height: 50px; animation: spin 1s linear infinite; margin: 0 auto 20px auto; }
        @keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
        .progress-bar-container { width: 80%; background-color: #e0e0e0; border-radius: 8px; margin: 15px auto; height: 20px; overflow: hidden; }
        .progress-bar { height: 100%; background-color: #2ecc71; width: 0%; transition: width 0.4s ease; }

        /* 報表上方工具列 */
        .report-toolbar { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; padding-bottom: 12px; margin-bottom: 12px; border-bottom: 2px solid #ecf0f1; }
        .toolbar-controls { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
        .filter-status { font-size: 13px; color: #555; background: #f2f4f6; padding: 5px 10px; border-radius: 5px; }
        .btn-filter { padding: 8px 14px; border: 2px solid #e67e22; border-radius: 6px; background: #fff; color: #d35400; font-size: 13px; font-weight: bold; cursor: pointer; transition: 0.2s; font-family: inherit; }
        .btn-filter:hover { background: #fef5e7; }
        .btn-filter.active { background: #e74c3c; border-color: #c0392b; color: #fff; }
        .btn-filter.active:hover { background: #c0392b; }
        #noErrorSheetsBanner { display: none; background: #e9f7ef; color: #1e8449; border: 1px solid #a9dfbf; padding: 14px 18px; border-radius: 6px; font-weight: bold; margin-bottom: 16px; text-align: center; }

        .skipped-info { background: #f2f4f6; border-left: 4px solid #7f8c8d; padding: 8px 14px; border-radius: 5px; font-size: 12px; color: #555; margin-bottom: 16px; }
        .empty-section-info { background: #f4f6f7; border-left: 4px solid #95a5a6; padding: 10px 14px; border-radius: 5px; font-size: 13px; color: #566573; margin-top: 8px; }
        .success { color: #27ae60; font-weight: bold; background: #e9f7ef; padding: 10px 14px; border-radius: 5px; }
        
        .correction-panel { background: #fff3cd; border-left: 6px solid #ffc107; padding: 14px 18px; border-radius: 6px; margin-bottom: 18px; }
        .correction-panel h4 { margin-top: 0; margin-bottom: 10px; color: #856404; font-size: 15px; }
        .correction-table { width: 100%; border-collapse: collapse; background: #fff; border-radius: 4px; overflow: hidden; }
        .correction-table th, .correction-table td { padding: 8px 10px; border: 1px solid #ffeeba; text-align: center; font-size: 13px; }
        .correction-table th { background: #ffe8a1; color: #856404; }

        /* 區塊標題 */
        .section-block { margin-top: 16px; margin-bottom: 18px; }
        .section-header {
            display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;
            background: #eef4f8; border-left: 5px solid #2980b9; padding: 8px 12px; border-radius: 4px;
            font-size: 14px; font-weight: bold; color: #2c3e50; margin-bottom: 8px;
        }
        .section-header-sub { font-size: 12px; font-weight: normal; color: #566573; }

        /* 結構與欄寬探測器 */
        .inspector-box { background: #eef6ff; border: 1px solid #b8daff; border-radius: 6px; padding: 10px 14px; margin-bottom: 14px; }
        .inspector-toggle { background: #2980b9; color: #fff; border: none; padding: 6px 12px; border-radius: 4px; cursor: pointer; font-size: 13px; font-weight: bold; font-family: inherit; }
        .inspector-toggle:hover { background: #1f6391; }
        .inspector-content { display: none; margin-top: 10px; max-height: 380px; overflow-y: auto; background: #fff; border: 1px solid #ccc; border-radius: 4px; padding: 10px; font-size: 12px; }
        .inspector-table { width: 100%; border-collapse: collapse; margin-bottom: 12px; }
        .inspector-table th, .inspector-table td { border: 1px solid #ddd; padding: 5px 8px; text-align: left; }
        .inspector-table th { background: #f1f5f9; position: sticky; top: 0; }

        /* 右側精簡瀏覽紀錄面板 (215px) */
        .history-panel { width: 215px; flex-shrink: 0; background: #fff; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.05); position: sticky; top: 16px; overflow: hidden; }
        .panel-actions { display: flex; gap: 6px; padding: 8px; background: #ecf0f1; border-bottom: 1px solid #dcdde1; }
        .action-btn { flex: 1; padding: 6px 4px; border: none; border-radius: 5px; font-size: 12px; font-weight: bold; cursor: pointer; transition: 0.2s; font-family: inherit; white-space: nowrap; }
        .btn-top { background: #2ecc71; color: #fff; }
        .btn-top:hover { background: #27ae60; }
        .btn-clear { background: #e74c3c; color: #fff; }
        .btn-clear:hover { background: #c0392b; }
        
        .history-header { background: #2c3e50; color: #fff; padding: 11px 12px; font-size: 14px; font-weight: bold; display: flex; justify-content: space-between; cursor: pointer; }
        .history-content { max-height: 75vh; overflow-y: auto; background: #fdfdfd; }
        .history-item { padding: 10px 10px; border-bottom: 1px solid #eee; display: flex; flex-direction: column; transition: background 0.2s; font-size: 13px; word-break: break-all; }
        .history-item:hover { background: #f0f8ff; }
        .history-item.active { background: #e1f0fa; border-left: 4px solid #2980b9; }
        .history-time { font-size: 11px; color: #7f8c8d; }
        
        /* 視覺化 Excel 網格 */
        .map-container { overflow-x: auto; border-radius: 8px; border: 1px solid #ddd; }
        .excel-map { border-collapse: collapse; width: 100%; table-layout: fixed; background: #fff; min-width: 760px; }
        .excel-map th { background-color: #ecf0f1; border: 1px solid #bdc3c7; font-size: 12px; padding: 6px 4px; position: sticky; top: 0; z-index: 2; }
        .excel-map th.row-num { width: 36px; }
        .excel-map th.col-width-error { background-color: #fadbd8 !important; color: #c0392b !important; border: 2px solid #e74c3c !important; cursor: help; }
        .excel-map th.col-width-error:hover { z-index: 25; }
        .excel-map th.col-width-error:hover .tooltip { opacity: 1; visibility: visible; }
        .excel-map th .tooltip { bottom: auto; top: 115%; }

        .excel-map td { border: 1px solid #e5e8e8; height: 32px; padding: 2px 4px; text-align: center; position: relative; font-size: 12px; overflow: visible; word-break: break-word; }
        .cell-valid { background-color: #eafaf1; color: #27ae60; }
        .cell-empty { background-color: #f9f9f9; color: #ccc; }
        .cell-error { background-color: #fadbd8; color: #c0392b; border: 2px solid #e74c3c !important; font-weight: bold; cursor: help; }
        .cell-warning { background-color: #fff3e0 !important; color: #e65100 !important; border: 2px solid #ffb74d !important; font-weight: bold; cursor: help; }
        .special-warning { background-color: #f3e5f5 !important; color: #6a1b9a !important; border: 2px solid #9c27b0 !important; font-weight: bold; cursor: help; }

        /* 智慧防裁切自動換行提示框 */
        .tooltip {
            position: absolute; background-color: rgba(0,0,0,0.9); color: #fff;
            padding: 8px 12px; border-radius: 6px; font-size: 12px; font-weight: normal;
            line-height: 1.5; text-align: left; bottom: 118%; left: 50%; transform: translateX(-50%);
            width: max-content; max-width: 320px; white-space: pre-line; word-break: break-word;
            opacity: 0; visibility: hidden; z-index: 9999; pointer-events: none;
            box-shadow: 0 3px 10px rgba(0,0,0,0.3);
        }
        .excel-map tr:nth-child(-n+6) .tooltip { bottom: auto; top: 118%; }
        .excel-map td:nth-child(-n+3) .tooltip, .excel-map th:nth-child(-n+3) .tooltip { left: 0; transform: none; }
        .excel-map td:nth-last-child(-n+3) .tooltip, .excel-map th:nth-last-child(-n+3) .tooltip { left: auto; right: 0; transform: none; }
        .cell-error:hover .tooltip, .special-warning:hover .tooltip, .cell-warning:hover .tooltip { opacity: 1; visibility: visible; }
        
        /* 三表分色外框與標籤 */
        .sheet-container { border: 2px solid #e0e0e0; border-radius: 8px; padding: 18px; margin-bottom: 28px; background: #fafbfc; }
        .sheet-container.sheet-summary { border-color: #f5cba7; background: #fefaf5; }
        .sheet-container.sheet-rating { border-color: #a9cce3; background: #f7fbfe; }
        .sheet-container.sheet-survey { border-color: #a9dfbf; background: #f7fcf9; }
        .sheet-title { margin-top: 0; color: #34495e; border-bottom: 2px solid #bdc3c7; padding: 10px; border-radius: 4px; transition: 0.2s; scroll-margin-top: 20px; cursor: pointer; display: flex; justify-content: space-between; font-size: 16px; }
        .sheet-title:hover { background-color: #e2e8f0; }
        .type-tag { display: inline-block; padding: 2px 8px; border-radius: 4px; font-size: 12px; margin-right: 6px; vertical-align: middle; }
        .tag-summary { background: #fdebd0; color: #b9770e; }
        .tag-rating { background: #d6eaf8; color: #1b4f72; }
        .tag-survey { background: #d5f5e3; color: #1e8449; }

        .meta-badges { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 12px; font-size: 12px; }
        .badge { background: #eef2f7; color: #34495e; padding: 4px 10px; border-radius: 12px; border: 1px solid #d5dde5; }
        .badge-ok { background: #e9f7ef; color: #1e8449; border-color: #a9dfbf; }
        .badge-err { background: #fdecea; color: #c0392b; border-color: #f5b7b1; font-weight: bold; }
    </style>
</head>
<body id="pageTop">
    <h2 class="header-title">🌊 台南水利清冊／評點表／各式調查表 - 智能視覺化校對系統</h2>

    <div class="layout-container">
        <div class="main-content">
            
            <!-- 上傳區塊 -->
            <div class="upload-box" id="uploadBox">
                <form id="uploadForm">
                    <input type="file" name="excel_file" id="excelFile" accept=".xlsx, .xlsm" required>
                    <button type="submit" style="padding: 8px 20px; font-weight: bold; cursor: pointer; background: #2980b9; color: #fff; border: none; border-radius: 5px;">上傳台南水利調查表 (.xlsx / .xlsm) 並開始校對</button>
                </form>
            </div>

            <!-- 載入動畫區塊 -->
            <div id="loadingOverlay">
                <div class="spinner"></div>
                <h3 style="color: #2980b9;">清冊、評點表與各式調查表正在背景低記憶體解析與資料庫核對中，請稍候... (<span id="progressText">0%</span>)</h3>
                <div class="progress-bar-container"><div class="progress-bar" id="progressBar"></div></div>
                <p style="color: #e74c3c; font-weight: bold; font-size: 11pt;">⚠️ 若工作表數量龐大，可能需要數分鐘處理，請勿關閉或重新整理網頁！</p>
                <p id="currentSheetText" style="color: #7f8c8d; font-size: 13px;"></p>
            </div>

            <!-- 渲染報表區塊 -->
            {% if record %}
            <div id="reportContainer">
                <div class="report-toolbar">
                    <div class="file-info" style="font-size:17px; font-weight: bold;">📄 本次校對完成：{{ record.filename }}</div>
                    <div class="toolbar-controls">
                        <span class="filter-status" id="filterStatusText">顯示中：全部工作表 (共 {{ record.sheets|length }} 張)</span>
                        <button type="button" id="errorFilterBtn" class="btn-filter" onclick="toggleErrorSheetsFilter()">🔍 一鍵只顯示有錯誤的工作表</button>
                    </div>
                </div>
                
                {% if record.skipped_sheets %}
                <div class="skipped-info">
                    ⏭️ 已自動略過 {{ record.skipped_sheets|length }} 張非校對工作表：{{ record.skipped_sheets|join('、') }}
                </div>
                {% endif %}

                <div id="noErrorSheetsBanner">
                    🎉 本次校對的所有工作表皆無異常，目前沒有需要顯示的錯誤工作表！
                </div>

                {% for sheet_name, s_data in record.sheets.items() %}
                {% set s_idx = loop.index %}
                {% set has_err = (s_data.error_list|length > 0) or (s_data.correction_list|length > 0) or (s_data.col_width_error_list|length > 0) %}
                <div class="sheet-container sheet-{{ s_data.sheet_type }}" data-has-error="{{ 'true' if has_err else 'false' }}">
                    <h3 class="sheet-title" id="sheet-{{ s_idx }}" onclick="toggleSheet('{{ s_idx }}')">
                        <span>
                            {% if s_data.sheet_type == 'summary' %}
                                <span class="type-tag tag-summary">清冊</span>
                            {% elif s_data.sheet_type == 'rating' %}
                                <span class="type-tag tag-rating">建物評點表</span>
                            {% else %}
                                <span class="type-tag tag-survey">各式調查表</span>
                            {% endif %}
                            {{ sheet_name }} (列印範圍：{{ s_data.print_area_str }})
                        </span>
                        <span id="icon-{{ s_idx }}">▼</span>
                    </h3>
                    <div id="content-{{ s_idx }}">
                        
                        <!-- 摘要狀態標籤 -->
                        <div class="meta-badges">
                            {% for b in s_data.meta_badges %}
                                <span class="badge {{ b.cls }}">{{ b.text }}</span>
                            {% endfor %}
                        </div>

                        {% if s_data.sections %}
                        <!-- 結構與欄寬探測器 -->
                        <div class="inspector-box">
                            <button type="button" class="inspector-toggle" onclick="toggleInspector('{{ s_idx }}')">
                                🔍 展開/收合「{{ sheet_name }}」欄寬、座標、字體與原始公式探測表 (共 {{ s_data.structure_info|length }} 格)
                            </button>
                            <div class="inspector-content" id="inspector-{{ s_idx }}">
                                <p style="margin:0 0 6px 0; font-weight:bold; color:#2c3e50;">📏 本表已啟用區塊各欄寬度對照 (偏移補償：{{ offset_val }}、容許誤差：±{{ tol_val }})</p>
                                <table class="inspector-table">
                                    <tr>
                                        <th>區塊</th><th>欄位</th><th>Excel 換算欄寬</th><th>XML 原始值</th><th>預設標準</th><th>狀態</th>
                                    </tr>
                                    {% for cw in s_data.col_width_inspector %}
                                    <tr>
                                        <td>{{ cw.section }}</td>
                                        <td><strong>{{ cw.col }} 欄</strong></td>
                                        <td>{{ cw.est_display }}</td>
                                        <td style="color:#7f8c8d;">{{ cw.raw_xml }}</td>
                                        <td>{{ cw.preset }}</td>
                                        <td>
                                            {% if cw.is_error %}
                                                <span style="color:#c0392b; font-weight:bold;">❌ 不符</span>
                                            {% else %}
                                                <span style="color:#27ae60; font-weight:bold;">✅ 正常</span>
                                            {% endif %}
                                        </td>
                                    </tr>
                                    {% endfor %}
                                </table>

                                <p style="margin:8px 0 6px 0; font-weight:bold; color:#2c3e50;">📋 儲存格座標、數值、原始公式與字體</p>
                                <table class="inspector-table">
                                    <tr>
                                        <th>區塊</th><th>座標</th><th>顯示數值</th><th>原始公式 / 內容</th><th>字體</th><th>合併範圍</th>
                                    </tr>
                                    {% for item in s_data.structure_info %}
                                    <tr>
                                        <td>{{ item.section }}</td>
                                        <td><strong>{{ item.coord }}</strong></td>
                                        <td>{{ item.val }}</td>
                                        <td style="color:#2980b9; font-family:monospace;">{{ item.formula }}</td>
                                        <td>{{ item.font_size }}pt</td>
                                        <td>{{ item.merge_info }}</td>
                                    </tr>
                                    {% endfor %}
                                </table>
                            </div>
                        </div>

                        {% if s_data.excess_rows %}
                            <p style="color: #c0392b; font-weight: bold; background: #fadbd8; padding: 10px; border-radius: 5px; font-size: 11pt;">⚠️ 注意事項：本工作表未設定列印範圍且資料超過預設列數上限，系統僅校對前 {{ default_max_row }} 列。</p>
                        {% endif %}

                        {% if s_data.correction_list %}
                        <div class="correction-panel">
                            <h4>⚠️ 發現「資料庫單價／單位／備註、評點級別、房屋跨表核對或公式驗算」不符：</h4>
                            <table class="correction-table">
                                <tr><th>區塊 / 位置</th><th>檢核項目</th><th>上傳檔案內容</th><th>系統校驗標準</th></tr>
                                {% for c in s_data.correction_list %}
                                <tr>
                                    <td>{{ c.section }}｜第 {{ c.row }} 列 ({{ c.coord }})</td>
                                    <td>{{ c.type }}</td>
                                    <td style="color:#c0392b; text-decoration: line-through;">{{ c.original }}</td>
                                    <td style="color:#27ae60; font-weight:bold; font-size:15px;">{{ c.correct }}</td>
                                </tr>
                                {% endfor %}
                            </table>
                        </div>
                        {% endif %}
                        
                        {% if not has_err %}
                            <p class="success">✅ 完美！本工作表所有已納入列印範圍的區塊，資料庫、跨表與公式檢核皆無異常。</p>
                        {% else %}
                            <p style="margin-bottom:8px;">💡 滑鼠移至<span style="color:#c0392b; font-weight:bold;">紅色欄名／紅色格子</span>查看錯誤，<span style="color:#e65100; font-weight:bold;">淺橘色格子</span>為非查估標準／小數點／㎥／字體提醒（共 {{ s_data.error_list|length }} 處異常）。</p>
                        {% endif %}

                        <!-- 分區塊渲染視覺化圖面 -->
                        {% for sec in s_data.sections %}
                        <div class="section-block">
                            <div class="section-header">
                                <span>📌 {{ sec.title }}（{{ sec.col_range_str }}｜{{ sec.row_range_str }}）</span>
                                <span class="section-header-sub">
                                    {% if sec.error_count == 0 %}
                                        <span style="color:#27ae60; font-weight:bold;">✅ 本區塊無異常</span>
                                    {% else %}
                                        <span style="color:#c0392b; font-weight:bold;">❌ 異常 {{ sec.error_count }} 處</span>
                                    {% endif %}
                                </span>
                            </div>
                            <div class="map-container">
                                <table class="excel-map">
                                    <tr>
                                        <th class="row-num"></th>
                                        {% for c in sec.visible_cols %}
                                            {% set cw = sec.col_width_status.get(c, {'is_error': False, 'error': ''}) %}
                                            <th class="{% if cw.is_error %}col-width-error{% endif %}">
                                                {{ get_col_letter(c) }}{% if cw.is_error %} ⚠️{% endif %}
                                                {% if cw.is_error %}
                                                    <div class="tooltip">{{ cw.error }}</div>
                                                {% endif %}
                                            </th>
                                        {% endfor %}
                                    </tr>
                                    {% for r in sec.rows %}
                                    <tr>
                                        <th class="row-num">{{ r }}</th>
                                        {% for c in sec.visible_cols %}
                                            {% set cell = sec.map_data.get((r, c), {'status': 'empty', 'text': '', 'error': ''}) %}
                                            <td class="{% if cell.status == 'special' %}special-warning{% else %}cell-{{ cell.status }}{% endif %}">
                                                {{ cell.text }}
                                                {% if cell.status in ('error', 'special', 'warning') %}
                                                    <div class="tooltip">{{ cell.error }}</div>
                                                {% endif %}
                                            </td>
                                        {% endfor %}
                                    </tr>
                                    {% endfor %}
                                </table>
                            </div>
                        </div>
                        {% endfor %}

                        {% else %}
                        <div class="empty-section-info">
                            ℹ️ 本工作表未設定列印範圍，或列印範圍未涵蓋任何須校對之區塊，依規定略過校對與顯示。
                        </div>
                        {% endif %}

                    </div>
                </div>
                {% endfor %}
            </div>
            {% endif %}
        </div>

        <div class="history-panel">
            <div class="panel-actions">
                <button type="button" class="action-btn btn-top" onclick="scrollToTop()">⬆️ 置頂</button>
                <button type="button" class="action-btn btn-clear" onclick="confirmClearHistory()">🗑️ 清除紀錄</button>
            </div>
            <div class="history-header" onclick="toggleHistory()">
                <span>📂 瀏覽紀錄</span><span>▼</span>
            </div>
            <div class="history-content" id="historyContent">
                {% for uid, hist in history.items()|reverse %}
                    <div class="history-item {% if uid == current_id %}active{% endif %}">
                        <div onclick="window.location.href='/?id={{ uid }}'" style="cursor: pointer; font-weight:bold; color: #2980b9;">
                            {{ hist.filename }} <br>
                            <span class="history-time">{{ hist.time }}</span>
                        </div>
                        <ul style="margin: 6px 0 0 0; padding-left: 16px; font-size: 12px; color: #555;">
                            {% for s_name, s_data in hist.sheets.items() %}
                                <li onclick="window.location.href='/?id={{ uid }}#sheet-{{ loop.index }}'" style="cursor: pointer; padding: 2px 0; text-decoration: underline;">
                                    {% if s_data.sheet_type == 'summary' %}[清]{% elif s_data.sheet_type == 'rating' %}[評]{% else %}[調]{% endif %}{{ s_name }} 
                                    {% if not s_data.sections %}
                                        <span style="color: #7f8c8d;">(略)</span>
                                    {% elif s_data.error_list|length == 0 and not s_data.correction_list and not s_data.col_width_error_list %}
                                        <span style="color: #27ae60; font-weight: bold;">(✅)</span>
                                    {% else %}
                                        <span style="color: #c0392b; font-weight: bold;">(❌ {{ s_data.error_list|length }})</span>
                                    {% endif %}
                                </li>
                            {% endfor %}
                        </ul>
                    </div>
                {% else %}
                    <div style="padding: 14px; text-align: center; color: #999; font-size: 12px;">尚無紀錄</div>
                {% endfor %}
            </div>
        </div>
    </div>

    <script>
        document.getElementById('uploadForm').onsubmit = async function(e) {
            e.preventDefault();
            let formData = new FormData(this);
            
            document.getElementById('uploadBox').style.display = 'none';
            document.getElementById('loadingOverlay').style.display = 'block';
            if(document.getElementById('reportContainer')) {
                document.getElementById('reportContainer').style.display = 'none';
            }

            try {
                let response = await fetch('/upload', { method: 'POST', body: formData });
                let data = await response.json();
                if (data.task_id) {
                    checkTaskStatus(data.task_id);
                } else {
                    alert("上傳失敗: " + (data.error || "未知錯誤"));
                    location.reload();
                }
            } catch (err) {
                alert("網路連線錯誤，請重試。");
                location.reload();
            }
        };

        async function checkTaskStatus(taskId) {
            try {
                let response = await fetch('/status/' + taskId);
                let data = await response.json();
                if (data.status === 'processing') {
                    document.getElementById('progressText').innerText = data.progress + "%";
                    document.getElementById('progressBar').style.width = data.progress + "%";
                    if (data.current_sheet) {
                        document.getElementById('currentSheetText').innerText = "目前正在處理: " + data.current_sheet;
                    }
                    setTimeout(() => checkTaskStatus(taskId), 1500);
                } else if (data.status === 'completed') {
                    document.getElementById('progressText').innerText = "100%";
                    document.getElementById('progressBar').style.width = "100%";
                    window.location.href = '/?id=' + data.record_id;
                } else if (data.status === 'error') {
                    alert("背景運算發生錯誤: " + data.message);
                    location.reload();
                }
            } catch (err) {
                setTimeout(() => checkTaskStatus(taskId), 2000);
            }
        }

        function toggleHistory() {
            let content = document.getElementById('historyContent');
            content.style.display = (content.style.display === 'none') ? 'block' : 'none';
        }

        function toggleSheet(sheetId) {
            let content = document.getElementById('content-' + sheetId);
            let icon = document.getElementById('icon-' + sheetId);
            if (content.style.display === 'none') {
                content.style.display = 'block';
                icon.innerHTML = '▼';
            } else {
                content.style.display = 'none';
                icon.innerHTML = '▲';
            }
        }

        function toggleInspector(sheetId) {
            let box = document.getElementById('inspector-' + sheetId);
            box.style.display = (box.style.display === 'block') ? 'none' : 'block';
        }

        function scrollToTop() {
            const uploadBox = document.getElementById('uploadBox');
            if (uploadBox) uploadBox.style.display = 'block';
            window.scrollTo({ top: 0, behavior: 'smooth' });
        }

        async function confirmClearHistory() {
            if (confirm("⚠️ 確定要清除所有瀏覽紀錄與暫存資料嗎？\\n\\n清除後可釋放伺服器記憶體避免卡頓，但已校對的歷史紀錄將無法復原。")) {
                try {
                    let response = await fetch('/clear_history', { method: 'POST' });
                    let data = await response.json();
                    if (data.status === 'cleared') window.location.href = '/';
                } catch (err) {
                    alert("清除紀錄時發生錯誤，請重試。");
                }
            }
        }

        let onlyErrorsMode = false;
        function toggleErrorSheetsFilter() {
            const sheets = document.querySelectorAll('.sheet-container');
            let errorSheetCount = 0;
            sheets.forEach(el => {
                if (el.getAttribute('data-has-error') === 'true') errorSheetCount++;
            });

            if (!onlyErrorsMode) {
                if (!confirm("⚠️ 確定要開啟「只顯示有錯誤的工作表」篩選嗎？\\n\\n本次共校對 " + sheets.length + " 張工作表，其中 " + errorSheetCount + " 張有異常。")) {
                    return;
                }
                onlyErrorsMode = true;
                sheets.forEach(el => {
                    el.style.display = (el.getAttribute('data-has-error') === 'true') ? 'block' : 'none';
                });
                const btn = document.getElementById('errorFilterBtn');
                btn.classList.add('active');
                btn.innerText = "📋 恢復顯示全部工作表";
                document.getElementById('filterStatusText').innerText = "篩選中：僅顯示有錯誤 (" + errorSheetCount + " / " + sheets.length + " 張)";
                const banner = document.getElementById('noErrorSheetsBanner');
                if (banner) banner.style.display = (errorSheetCount === 0) ? 'block' : 'none';
            } else {
                if (!confirm("⚠️ 確定要關閉篩選並「恢復顯示全部工作表」嗎？")) return;
                onlyErrorsMode = false;
                sheets.forEach(el => { el.style.display = 'block'; });
                const btn = document.getElementById('errorFilterBtn');
                btn.classList.remove('active');
                btn.innerText = "🔍 一鍵只顯示有錯誤的工作表";
                document.getElementById('filterStatusText').innerText = "顯示中：全部工作表 (共 " + sheets.length + " 張)";
                const banner = document.getElementById('noErrorSheetsBanner');
                if (banner) banner.style.display = 'none';
            }
        }
    </script>
</body>
</html>
"""

# ==============================================================================
# 🧩 【多區塊視覺化渲染、資料庫比對與公式驗算引擎】
# ==============================================================================
def process_sheet_unified(
    sheet_type, sheet_name, wb_data, ws_data, ws_formula,
    sheet_merges_cache, rating_db, rating_db_label,
    items_db, items_db_label,
    pre_cross_errors=None, pre_cross_corrs=None, matched_rating_name=None
):
    if sheet_type == "summary":
        section_defs = SUMMARY_SECTIONS
        preset_widths = PRESET_SUMMARY_WIDTHS
    elif sheet_type == "rating":
        section_defs = RATING_SECTIONS
        preset_widths = PRESET_RATING_WIDTHS
    else:
        section_defs = SURVEY_SECTIONS
        preset_widths = PRESET_SURVEY_WIDTHS

    print_area = ws_formula.print_area
    print_area_str = str(print_area) if print_area else "未設定"
    pa_rects = parse_print_area_rects(print_area, fallback_max_row=ws_data.max_row)
    hidden_cols = get_hidden_cols(ws_formula)
    merged_ranges = sheet_merges_cache.get(sheet_name, [])

    resolved_sections, excess_rows = resolve_section_ranges(
        section_defs, pa_rects, ws_data.max_row, hidden_cols
    )

    error_list = []
    correction_list = list(pre_cross_corrs or [])
    col_width_error_list = []
    col_width_inspector = []
    structure_info = []
    rendered_sections = []

    formula_checked_count = 0
    cross_link_count = 0
    db_ok_count = 0
    db_err_count = 0
    db_unlisted_count = 0

    # 追蹤已在視覺化區塊中消耗的預先跨表錯誤 (避免像評點表 V19 位於列印線外時漏計 error_list)
    consumed_cross_coords = set()

    for sec in resolved_sections:
        sec_title = sec["title"]
        visible_cols = sec["visible_cols"]
        rows_list = sec["rows"]
        vis_col_set = set(visible_cols)
        rows_set = set(rows_list)

        cw_status, cw_errs, cw_insp = check_column_widths(ws_formula, visible_cols, preset_widths)
        for cw_e in cw_errs:
            error_list.append(f"❌ [{sec_title}] {cw_e['msg']}")
            col_width_error_list.append(cw_e)
        for item in cw_insp:
            item["section"] = sec_title
            col_width_inspector.append(item)

        sec_calc_errors = {}
        sec_unlisted_cells = set()
        sec_map_data = {}
        sec_err_count = len(cw_errs)

        # 匯入落在本區塊內的跨表比對錯誤
        if pre_cross_errors:
            for (er, ec), msgs in pre_cross_errors.items():
                if er in rows_set and ec in vis_col_set:
                    for m in msgs:
                        add_cell_error(sec_calc_errors, er, ec, m, merged_ranges)
                    consumed_cross_coords.add((er, ec))

        # ---------------- 【清冊專屬：依 F 欄種類檢核 tainan_items_db.txt】 ----------------
        if sheet_type == "summary" and sec_title == "發價清冊":
            s_start_r = TAINAN_RULES["summary_data_start_row"]
            for row in rows_list:
                if row < s_start_r:
                    continue
                b_txt = normalize_text(get_cell_value_safe(ws_data, row, 2, merged_ranges))
                if any(kw in b_txt for kw in ("小計", "合計", "總計", "注意事項", "調查單位", "以下空白")):
                    continue

                f_kind_raw = get_cell_value_safe(ws_data, row, 6, merged_ranges)
                f_kind = normalize_text(f_kind_raw)
                if not f_kind or f_kind in ("種類", "房屋"):
                    continue

                c_name = str(get_cell_value_safe(ws_data, row, 3, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                if not c_name:
                    c_name = str(get_cell_value_safe(ws_data, row, 7, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                d_spec = str(get_cell_value_safe(ws_data, row, 4, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                if not d_spec:
                    d_spec = str(get_cell_value_safe(ws_data, row, 8, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()

                if not c_name:
                    continue

                matched = match_summary_item_entry(f_kind, c_name, d_spec, items_db)
                if matched is None:
                    db_unlisted_count += 1
                    sec_unlisted_cells.add((row, 3))
                    if d_spec:
                        sec_unlisted_cells.add((row, 4))
                    o_chk = get_cell_value_safe(ws_data, row, 15, merged_ranges)
                    if o_chk is not None and str(o_chk).strip() != "":
                        sec_unlisted_cells.add((row, 15))
                else:
                    row_has_db_err = False
                    # 1. 檢核 O 欄單價
                    if matched["price"] is not None:
                        o_raw = get_cell_value_safe(ws_data, row, 15, merged_ranges)
                        if not is_pure_number(o_raw):
                            row_has_db_err = True
                            add_cell_error(
                                sec_calc_errors, row, 15,
                                f"單價空白或非數字，[{matched['kind']}]標準單價應為 {matched['price']:,.2f}",
                                merged_ranges
                            )
                            correction_list.append({
                                "section": sec_title, "row": row, "coord": f"O{row}",
                                "type": f"資料庫單價核對 ({matched['kind']}｜{c_name})",
                                "original": "(空/非數字)", "correct": f"{matched['price']:,.2f}"
                            })
                        elif abs(to_decimal(o_raw) - matched["price"]) > Decimal("0.01"):
                            row_has_db_err = True
                            act_p = to_decimal(o_raw)
                            add_cell_error(
                                sec_calc_errors, row, 15,
                                f"單價與[{matched['kind']}]資料庫不符，應為 {matched['price']:,.2f} (目前 {act_p:,.2f})",
                                merged_ranges
                            )
                            correction_list.append({
                                "section": sec_title, "row": row, "coord": f"O{row}",
                                "type": f"資料庫單價核對 ({matched['kind']}｜{c_name})",
                                "original": f"{act_p:,.2f}", "correct": f"{matched['price']:,.2f}"
                            })

                    # 2. 檢核 R 欄單位
                    if matched["unit"]:
                        r_raw = str(get_cell_value_safe(ws_data, row, 18, merged_ranges) or "").strip()
                        if normalize_unit(r_raw) != normalize_unit(matched["unit"]):
                            row_has_db_err = True
                            add_cell_error(
                                sec_calc_errors, row, 18,
                                f"單位與[{matched['kind']}]資料庫不符，應為「{matched['unit']}」",
                                merged_ranges
                            )
                            correction_list.append({
                                "section": sec_title, "row": row, "coord": f"R{row}",
                                "type": f"資料庫單位核對 ({matched['kind']}｜{c_name})",
                                "original": r_raw or "(空白)", "correct": matched["unit"]
                            })

                    # 3. 檢核 V 欄 (V:X 合併) 備註
                    if matched["remarks"]:
                        v_raw = str(get_cell_value_safe(ws_data, row, 22, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                        v_norm = normalize_text(v_raw)
                        missing_rems = [rm for rm in matched["remarks"] if normalize_text(rm) not in v_norm]
                        if missing_rems:
                            row_has_db_err = True
                            miss_str = "、".join(missing_rems)
                            add_cell_error(
                                sec_calc_errors, row, 22,
                                f"備註未包含[{matched['kind']}]標準文字：「{miss_str}」",
                                merged_ranges
                            )
                            correction_list.append({
                                "section": sec_title, "row": row, "coord": f"V{row}",
                                "type": f"資料庫備註核對 ({matched['kind']}｜{c_name})",
                                "original": (v_raw[:18] + "..") if len(v_raw) > 18 else (v_raw or "(空白)"),
                                "correct": f"應含：{miss_str}"
                            })

                    if row_has_db_err:
                        db_err_count += 1
                    else:
                        db_ok_count += 1

        # ---------------- 【評點表專屬：檢核 T~AB 欄是否符合 tainan_rating_db.txt】 ----------------
        if sheet_type == "rating" and sec_title == "建物標示調查紀錄":
            finish_db = rating_db.get("finish", [])
            struct_price_db = rating_db.get("struct_price", [])

            for (l_col, r_col) in RATING_BUILDING_COL_PAIRS:
                if l_col not in vis_col_set and r_col not in vis_col_set:
                    continue
                l_let = openpyxl.utils.get_column_letter(l_col)
                r_let = openpyxl.utils.get_column_letter(r_col)

                # (A) 第 9~13 列粉裝造作 (外牆、內牆、天花板、地板、門窗)
                for (f_row, f_cat) in RATING_FINISH_ROWS:
                    if f_row not in rows_set:
                        continue
                    mat_val = str(get_cell_value_safe(ws_data, f_row, r_col, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                    grade_val = str(get_cell_value_safe(ws_data, f_row, l_col, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                    if not mat_val and not grade_val:
                        continue

                    if mat_val:
                        matched_f = match_rating_finish_entry(f_cat, mat_val, finish_db)
                        if matched_f is None:
                            db_unlisted_count += 1
                            sec_unlisted_cells.add((f_row, r_col))
                            if grade_val:
                                sec_unlisted_cells.add((f_row, l_col))
                        else:
                            if normalize_text(grade_val) != normalize_text(matched_f["grade"]):
                                db_err_count += 1
                                add_cell_error(
                                    sec_calc_errors, f_row, l_col,
                                    f"「{f_cat}－{mat_val}」級別與評點資料庫不符，應為「{matched_f['grade']}」",
                                    merged_ranges
                                )
                                correction_list.append({
                                    "section": sec_title, "row": f_row, "coord": f"{l_let}{f_row}",
                                    "type": f"評點庫級別核對 ({f_cat}｜{mat_val})",
                                    "original": grade_val or "(空白)", "correct": matched_f["grade"]
                                })
                            else:
                                db_ok_count += 1

                # (B) 第 14~17 列：構造基準單價、超高/偏低計算式與 U14 / U17 單價一致性驗算
                struct_val = str(get_cell_value_safe(ws_data, 5, r_col, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                floor_val = str(get_cell_value_safe(ws_data, 7, l_col, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                total_grade = str(get_cell_value_safe(ws_data, 16, l_col, merged_ranges) or "").replace("\r", "").replace("\n", "").strip()
                p14_raw = get_cell_value_safe(ws_data, 14, l_col, merged_ranges)
                p17_raw = get_cell_value_safe(ws_data, 17, l_col, merged_ranges)
                calc15_raw = get_cell_value_safe(ws_data, 15, r_col, merged_ranges)

                p14_dec = to_decimal(p14_raw) if is_pure_number(p14_raw) else None
                p17_dec = to_decimal(p17_raw) if is_pure_number(p17_raw) else None

                # 若 V15 填寫超高/偏低算式，驗算其結果是否吻合 U14 與 U17
                calc15_val = eval_math_expr_with_pct(calc15_raw)
                if calc15_val is not None:
                    exp_p = Decimal(custom_round(calc15_val, 0))
                    if p14_dec is not None and abs(p14_dec - exp_p) > Decimal("0.5"):
                        add_cell_error(sec_calc_errors, 14, l_col, f"單價與 {r_let}15 計算結果 ({exp_p:,}) 不符", merged_ranges)
                        correction_list.append({
                            "section": sec_title, "row": 14, "coord": f"{l_let}14",
                            "type": f"超高/偏低單價驗算 ({r_let}15)",
                            "original": f"{p14_dec:,}", "correct": f"{exp_p:,}"
                        })
                    if p17_dec is not None and abs(p17_dec - exp_p) > Decimal("0.5"):
                        add_cell_error(sec_calc_errors, 17, l_col, f"單價與 {r_let}15 計算結果 ({exp_p:,}) 不符", merged_ranges)
                        correction_list.append({
                            "section": sec_title, "row": 17, "coord": f"{l_let}17",
                            "type": f"超高/偏低單價驗算 ({r_let}15)",
                            "original": f"{p17_dec:,}", "correct": f"{exp_p:,}"
                        })
                elif p14_dec is not None and p17_dec is not None and abs(p14_dec - p17_dec) > Decimal("0.5"):
                    add_cell_error(sec_calc_errors, 17, l_col, f"單價 ({p17_dec:,}) 與 {l_let}14 ({p14_dec:,}) 不符", merged_ranges)

                # 若評點資料庫有建置「構造單價」，且未填超高/偏低計算式，則直接比對基準單價；若有算式，檢核算式是否使用正確基準單價
                if struct_val and total_grade and struct_price_db:
                    matched_sp = match_rating_struct_price_entry(struct_val, floor_val, total_grade, struct_price_db)
                    if matched_sp is not None:
                        base_p = matched_sp["base_price"]
                        if calc15_raw is not None and str(calc15_raw).strip() != "":
                            base_p_str = str(int(base_p)) if (base_p % 1) == 0 else str(base_p)
                            if base_p_str not in normalize_dim_expr(calc15_raw):
                                add_cell_error(
                                    sec_calc_errors, 15, r_col,
                                    f"超高/偏低算式未採用「{struct_val}/{total_grade}」標準基準單價 {base_p:,}",
                                    merged_ranges
                                )
                        elif p17_dec is not None and abs(p17_dec - base_p) > Decimal("0.5"):
                            add_cell_error(
                                sec_calc_errors, 17, l_col,
                                f"「{struct_val}/{total_grade}」標準單價應為 {base_p:,} (目前 {p17_dec:,})",
                                merged_ranges
                            )
                            correction_list.append({
                                "section": sec_title, "row": 17, "coord": f"{l_let}17",
                                "type": f"評點庫構造單價 ({struct_val}｜{total_grade})",
                                "original": f"{p17_dec:,}", "correct": f"{base_p:,}"
                            })

        # ---------------- 【區塊內通用公式與尺寸算式驗算】 ----------------
        for row in rows_list:
            for col in visible_cols:
                cell_f = ws_formula.cell(row=row, column=col)
                cell_d = ws_data.cell(row=row, column=col)
                coord = cell_f.coordinate
                f_val = cell_f.value
                d_val = cell_d.value

                if isinstance(f_val, str) and f_val.strip().startswith("="):
                    formula_checked_count += 1
                    if "!" in f_val:
                        cross_link_count += 1
                    is_err, exp_disp, err_msg, err_type = verify_generic_excel_formula(
                        wb_data, ws_data, f_val, d_val, merged_ranges, sheet_merges_cache
                    )
                    if is_err:
                        add_cell_error(sec_calc_errors, row, col, err_msg, merged_ranges)
                        correction_list.append({
                            "section": sec_title, "row": row, "coord": coord,
                            "type": err_type,
                            "original": format_cell_display(d_val) or "(空)",
                            "correct": exp_disp,
                        })

                if isinstance(d_val, str):
                    dim_ok, _, dim_err = validate_and_eval_dimension_text(d_val)
                    if not dim_ok:
                        add_cell_error(sec_calc_errors, row, col, dim_err, merged_ranges)

        # ---------------- 【組合區塊視覺化網格與結構探測表】 ----------------
        for row in rows_list:
            for col in visible_cols:
                cell_f = ws_formula.cell(row=row, column=col)
                cell_d = ws_data.cell(row=row, column=col)
                coord = cell_f.coordinate

                is_phantom = False
                merge_range_str = "無"
                for mr in merged_ranges:
                    min_col, min_row, max_mr_col, mr_max_row = mr.bounds
                    if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
                        if row == min_row and col == min_col:
                            merge_range_str = str(mr)
                        else:
                            is_phantom = True
                        break

                errors = sec_calc_errors.get((row, col), []).copy()

                if is_phantom:
                    if errors:
                        err_msg = "\n".join(errors) if len(errors) > 1 else errors[0]
                        sec_map_data[(row, col)] = {'status': 'error', 'text': '(合併)', 'error': err_msg}
                        error_list.append(f"❌ [{sec_title}] {coord}: {'、'.join(errors)}")
                        sec_err_count += 1
                    else:
                        sec_map_data[(row, col)] = {'status': 'empty', 'text': ''}
                    continue

                raw_src = cell_d.value if cell_d.value is not None else cell_f.value
                is_blank = (raw_src is None) or (str(raw_src).strip() == "")

                if is_blank:
                    if errors:
                        err_msg = "\n".join(errors) if len(errors) > 1 else errors[0]
                        sec_map_data[(row, col)] = {'status': 'error', 'text': '(空)', 'error': err_msg}
                        error_list.append(f"❌ [{sec_title}] {coord}: {'、'.join(errors)}")
                        sec_err_count += 1
                    else:
                        sec_map_data[(row, col)] = {'status': 'empty', 'text': ''}
                    continue

                font_size = cell_f.font.size if cell_f.font else None
                val_display = format_cell_display(raw_src)
                formula_str = str(cell_f.value if cell_f.value is not None else "").strip()

                if len(structure_info) < 350:
                    structure_info.append({
                        "section": sec_title,
                        "coord": coord,
                        "val": str(cell_d.value if cell_d.value is not None else "")[:28],
                        "formula": formula_str[:42],
                        "font_size": font_size,
                        "merge_info": merge_range_str,
                    })

                warn_reasons = []
                if (row, col) in sec_unlisted_cells:
                    warn_reasons.append("非查估標準")

                if sheet_type == "rating" and sec_title == "建物標示調查紀錄":
                    dec_src = cell_d.value if cell_d.value is not None else (
                        cell_f.value if not formula_str.startswith("=") else None
                    )
                    if has_decimal_point(dec_src):
                        warn_reasons.append("含有小數點")

                if has_cubic_meter(raw_src):
                    warn_reasons.append("㎥ (立方公尺)")

                if TAINAN_RULES["enable_font_check"]:
                    expected_fs = TAINAN_RULES["default_font_size"]
                    if font_size is None or abs(float(font_size) - expected_fs) > 0.01:
                        curr_fs = f"{float(font_size):g}pt" if font_size is not None else "未設定"
                        warn_reasons.append(f"字體應為 {expected_fs:g}pt (目前 {curr_fs})")

                if errors:
                    for w in warn_reasons:
                        errors.append("㎥" if w.startswith("㎥") else w)
                    err_msg = "\n".join(errors) if len(errors) > 1 else errors[0]
                    sec_map_data[(row, col)] = {'status': 'error', 'text': val_display, 'error': err_msg}
                    error_list.append(f"❌ [{sec_title}] {coord}: {'、'.join(errors)}")
                    sec_err_count += 1
                elif warn_reasons:
                    sec_map_data[(row, col)] = {
                        'status': 'warning',
                        'text': val_display,
                        'error': "提醒：" + "、".join(warn_reasons)
                    }
                else:
                    sec_map_data[(row, col)] = {'status': 'valid', 'text': val_display}

        col_range_str = f"{openpyxl.utils.get_column_letter(visible_cols[0])}～{openpyxl.utils.get_column_letter(visible_cols[-1])} 欄"
        row_range_str = f"第 {rows_list[0]}～{rows_list[-1]} 列"
        rendered_sections.append({
            "title": sec_title,
            "col_range_str": col_range_str,
            "row_range_str": row_range_str,
            "visible_cols": visible_cols,
            "rows": rows_list,
            "col_width_status": cw_status,
            "map_data": sec_map_data,
            "error_count": sec_err_count,
        })

    # 若有落在列印範圍外的跨表錯誤 (例如評點表第 19 列 KEY建物尺寸)，仍計入 error_list 以免遺漏
    if pre_cross_errors:
        for (er, ec), msgs in pre_cross_errors.items():
            if (er, ec) not in consumed_cross_coords:
                coord_out = f"{openpyxl.utils.get_column_letter(ec)}{er}"
                error_list.append(f"❌ {coord_out}: {'、'.join(msgs)}")

    # 組合頂部摘要標籤
    if rendered_sections:
        sec_names = "、".join(f"{s['title']}({s['col_range_str']})" for s in rendered_sections)
        meta_badges = [
            {"text": f"已啟用區塊：{sec_names}", "cls": "badge-ok"},
            {"text": f"偵測公式：{formula_checked_count} 格 (跨表 {cross_link_count} 格)", "cls": ""},
        ]
        if sheet_type == "summary":
            meta_badges.append({"text": f"對應評點表：{matched_rating_name or '無 / 未找到'}", "cls": ""})
            meta_badges.append({"text": f"清冊庫：{items_db_label}", "cls": ""})
            meta_badges.append({
                "text": f"📚 資料庫比對：符合 {db_ok_count} / 異常 {db_err_count} / 非查估標準 {db_unlisted_count}",
                "cls": "badge-err" if db_err_count > 0 else "badge-ok"
            })
        elif sheet_type == "rating":
            meta_badges.append({"text": f"評點庫：{rating_db_label}", "cls": ""})
            if (db_ok_count + db_err_count + db_unlisted_count) > 0:
                meta_badges.append({
                    "text": f"📚 評點庫比對：符合 {db_ok_count} / 異常 {db_err_count} / 非查估標準 {db_unlisted_count}",
                    "cls": "badge-err" if db_err_count > 0 else "badge-ok"
                })
        elif sheet_type == "survey":
            meta_badges.append({"text": "已自動忽略第 1～6 列", "cls": ""})

        if preset_widths:
            if len(col_width_error_list) == 0:
                meta_badges.append({"text": "📏 欄寬檢核：全數符合", "cls": "badge-ok"})
            else:
                meta_badges.append({"text": f"📏 欄寬異常：{len(col_width_error_list)} 欄", "cls": "badge-err"})
    else:
        meta_badges = [{"text": "列印範圍未涵蓋校對區塊（略過校對與顯示）", "cls": ""}]

    return {
        'sheet_type': sheet_type,
        'sections': rendered_sections,
        'error_list': error_list,
        'correction_list': correction_list,
        'col_width_error_list': col_width_error_list,
        'col_width_inspector': col_width_inspector,
        'structure_info': structure_info,
        'print_area_str': print_area_str,
        'excess_rows': excess_rows,
        'meta_badges': meta_badges,
    }

# ==============================================================================
# 📊 【背景批次校對執行緒 (低記憶體單表釋放 + 跨表預掃描)】
# ==============================================================================
def background_process_excel(task_id, filepath, original_filename):
    sanitized_filepath = None
    try:
        gc.enable()
        history_db.clear()
        gc.collect()

        rating_db, rating_db_label = load_tainan_rating_db()
        items_db, items_db_label = load_tainan_items_db()
        wb_data, wb_formula, sanitized_filepath = load_workbooks_safely(filepath)

        sheets_data = {}
        skipped_sheets = []
        active_sheets = []

        sheet_merges_cache = {}
        for s_name in wb_formula.sheetnames:
            sheet_merges_cache[s_name] = list(wb_formula[s_name].merged_cells.ranges)
            s_type = classify_sheet(s_name)
            if s_type == "skip":
                skipped_sheets.append(s_name)
            else:
                active_sheets.append((s_name, s_type))

        # 預先萃取所有評點表 U~AB 欄建物資料 (在逐表清除 _cells 前完成，不受工作表前後順序影響)
        rating_blocks_by_sheet = {}
        for s_name, s_type in active_sheets:
            if s_type == "rating":
                rating_blocks_by_sheet[s_name] = extract_rating_t_ab_blocks(
                    wb_data[s_name], wb_formula[s_name], sheet_merges_cache[s_name]
                )

        # 預先執行清冊 (F欄=房屋) ⇔ 評點表 (U~AB 欄) 雙向跨表核對
        (
            summary_cross_errors,
            summary_cross_corrs,
            rating_cross_errors,
            rating_cross_corrs,
            summary_matched_rating,
        ) = run_house_cross_sheet_checks(
            active_sheets, wb_data, wb_formula, sheet_merges_cache, rating_blocks_by_sheet
        )

        total_sheets = max(len(active_sheets), 1)

        for idx, (sheet_name, s_type) in enumerate(active_sheets):
            tasks_db[task_id]['progress'] = int((idx / total_sheets) * 100)
            tasks_db[task_id]['current_sheet'] = f"[{s_type}] {sheet_name}"

            ws_data = wb_data[sheet_name]
            ws_formula = wb_formula[sheet_name]

            if s_type == "summary":
                pre_e = summary_cross_errors.get(sheet_name)
                pre_c = summary_cross_corrs.get(sheet_name)
                matched_r = summary_matched_rating.get(sheet_name)
            elif s_type == "rating":
                pre_e = rating_cross_errors.get(sheet_name)
                pre_c = rating_cross_corrs.get(sheet_name)
                matched_r = None
            else:
                pre_e, pre_c, matched_r = None, None, None

            sheets_data[sheet_name] = process_sheet_unified(
                s_type, sheet_name, wb_data, ws_data, ws_formula,
                sheet_merges_cache, rating_db, rating_db_label,
                items_db, items_db_label,
                pre_cross_errors=pre_e, pre_cross_corrs=pre_c,
                matched_rating_name=matched_r
            )
            ws_formula._cells.clear()
            gc.collect()

        wb_data.close()
        wb_formula.close()
        del wb_data
        del wb_formula
        gc.collect()

        record_id = str(uuid.uuid4())[:8]
        history_db[record_id] = {
            'filename': original_filename,
            'time': time.strftime("%H:%M:%S"),
            'sheets': sheets_data,
            'skipped_sheets': skipped_sheets
        }

        tasks_db[task_id]['status'] = 'completed'
        tasks_db[task_id]['record_id'] = record_id

    except Exception as e:
        detail = f"{e} (底層原因: {e.__cause__})" if getattr(e, "__cause__", None) else str(e)
        tasks_db[task_id]['status'] = 'error'
        tasks_db[task_id]['message'] = detail
    finally:
        for p in (filepath, sanitized_filepath):
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass

# --- 路由設定 ---

@app.route("/", methods=["GET"])
def index():
    record_id = request.args.get('id')
    common_ctx = dict(
        history=history_db,
        offset_val=TAINAN_RULES["col_width_xml_offset"],
        tol_val=TAINAN_RULES["col_width_tolerance"],
        default_max_row=TAINAN_RULES["default_max_row"],
        get_col_letter=openpyxl.utils.get_column_letter
    )
    if record_id and record_id in history_db:
        return render_template_string(HTML_TEMPLATE, record=history_db[record_id], current_id=record_id, **common_ctx)
    return render_template_string(HTML_TEMPLATE, record=None, current_id=None, **common_ctx)

@app.route("/upload", methods=["POST"])
def upload():
    file = request.files.get("excel_file")
    if file and (file.filename.endswith('.xlsx') or file.filename.endswith('.xlsm')):
        task_id = str(uuid.uuid4())
        temp_dir = tempfile.gettempdir()
        filepath = os.path.join(temp_dir, f"{task_id}_{file.filename}")
        file.save(filepath)

        tasks_db[task_id] = {'status': 'processing', 'progress': 0, 'current_sheet': ''}
        thread = threading.Thread(target=background_process_excel, args=(task_id, filepath, file.filename))
        thread.start()
        return jsonify({"task_id": task_id})
    return jsonify({"error": "不支援的檔案格式，請上傳 .xlsx 或 .xlsm 檔案"})

@app.route("/status/<task_id>", methods=["GET"])
def task_status(task_id):
    task = tasks_db.get(task_id)
    if task:
        return jsonify(task)
    return jsonify({"status": "error", "message": "找不到該任務"})

@app.route("/clear_history", methods=["POST"])
def clear_history():
    history_db.clear()
    finished_tasks = [tid for tid, t in tasks_db.items() if t.get('status') != 'processing']
    for tid in finished_tasks:
        del tasks_db[tid]
    gc.collect()
    return jsonify({"status": "cleared"})

if __name__ == "__main__":
    app.run(debug=True, port=5000)