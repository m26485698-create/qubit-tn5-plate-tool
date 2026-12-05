#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Qubit dsDNA (BR / HS) 96孔酶标仪荧光值批量换算 DNA 浓度脚本 (适用于 Linux 服务器 / 本地)

核心特性:
1. 直接解析 Tecan Spark 导出的原始 .xlsx（自动跳过前方仪器参数行并提取 Gain/温度/时间），
   无需手动打开 Excel 删除表头或复制粘贴；同时兼容手工拼接的多板合并表 (.xlsx/.csv/.tsv/.txt)。
2. 自动质控 (QC)：检测标准品缺失、OVER 饱和、S1<=S0、S1/S0 信噪比偏低、负值/低浓度及超标曲上限。
3. 零外部依赖也能跑：若服务器未安装 openpyxl，自动启用内置 XML 解析器读取 .xlsx 并输出 CSV/TSV；
   若已安装 openpyxl (pip install openpyxl)，额外输出带条件高亮的多 Sheet 汇总 Excel。
4. 可选均一化稀释计算：指定 --target-conc 与 --target-vol 时，自动计算每孔加 DNA 与加水的体积。

使用示例:
    # 方式 1：直接修改下方【用户配置区】的 INPUT_DIR / OUTPUT_DIR 后运行
    python3 qubit_batch_calc.py

    # 方式 2：在命令行直接指定输入与输出目录（会覆盖上方默认配置，输出目录不存在会自动新建）
    python3 qubit_batch_calc.py -i /path/to/raw_plates -o /path/to/new_results
    python3 qubit_batch_calc.py -i ./raw_plates -o ./results --sample-vol 2 --kit br
    python3 qubit_batch_calc.py -i ./raw_plates -o ./results --target-conc 10 --target-vol 20
"""

# ===========================================================================
# 【用户配置区】可直接修改这里的路径和常用参数，改完后直接运行 python3 qubit_batch_calc.py
# 说明：如果在命令行传了 -i / -o 等参数，则以命令行参数为准（覆盖这里的配置）
# ===========================================================================
INPUT_DIR = "./raw_plates"       # 要分析的原始文件目录（也可填单个 .xlsx/.csv/.tsv 文件路径）
OUTPUT_DIR = "./qubit_results"   # 输出的新文件夹路径（不存在会自动创建）
RECURSIVE = False                # 是否连同子文件夹一起递归扫描 (True / False)

KIT = "br"                       # 试剂盒预设: "br" (S1=100 ng/uL) 或 "hs" (S1=10 ng/uL)
SAMPLE_VOL = 5.0                 # 样品 DNA 加入体积 (uL)
BLANK_WELL = "G12"               # 标准品 S0 (0 ng/uL) 孔位（重复孔写 "G11,G12"）
STD_WELL = "H12"                 # 标准品 S1 孔位（重复孔写 "H11,H12"）
FILL_STD_WITH_MEAN = True        # 是否用整板其余 94 个有效样本的均值填充 S0/S1 孔位 (True / False)
# ===========================================================================

import argparse
import csv
import math
import os
import posixpath
import re
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

ROWS = ["A", "B", "C", "D", "E", "F", "G", "H"]
COLS = list(range(1, 13))
PLACEHOLDER_LABELS = {"", "<>", "none", "null", "plate", "well", "row", "rows", "id", "sample"}
GENERIC_SHEET_NAMES = {"sheet1", "sheet 1", "result sheet", "results", "data", "table1"}
GENERIC_SPARK_LABEL_RE = re.compile(r"^(label\s*\d*|fluorescence.*|default|gre\d+.*|plate\s*\d*|none)$", re.IGNORECASE)
SUPPORTED_EXTS = {".xlsx", ".xls", ".csv", ".tsv", ".txt"}

KIT_PRESETS = {
    "br": {"std_conc": 100.0, "std_vol": 10.0, "min_assay_ng": 2.0},
    "hs": {"std_conc": 10.0, "std_vol": 10.0, "min_assay_ng": 0.2},
}


@dataclass
class PlateRaw:
    plate_name: str
    source_file: str
    sheet_name: str
    values: Dict[Tuple[str, int], Any]
    metadata: Dict[str, str] = field(default_factory=dict)
    fallback_file_name: str = ""
    name_source: str = "file"


@dataclass
class PlateResult:
    plate_name: str
    source_file: str
    sheet_name: str
    metadata: Dict[str, str]
    s0_rfu: Optional[float]
    s1_rfu: Optional[float]
    s1_s0_ratio: Optional[float]
    factor: float
    qc_status: str
    conc_matrix: Dict[Tuple[str, int], Optional[float]]
    raw_matrix: Dict[Tuple[str, int], Any]
    status_matrix: Dict[Tuple[str, int], str]
    long_rows: List[Dict[str, Any]]
    summary: Dict[str, Any]


def natural_sort_key(text: str) -> List[Any]:
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", str(text))]


def parse_wells(spec: str) -> List[Tuple[str, int]]:
    wells: List[Tuple[str, int]] = []
    for token in re.split(r"[,;\s]+", spec.strip()):
        if not token:
            continue
        m = re.fullmatch(r"([A-Ha-h])0?([1-9]|1[0-2])", token)
        if not m:
            raise ValueError(f"无效孔位格式: '{token}' (示例: G12 或 G11,G12)")
        wells.append((m.group(1).upper(), int(m.group(2))))
    if not wells:
        raise ValueError(f"孔位列表为空: '{spec}'")
    return wells


def sanitize_sheet_name(name: str, used: set) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip() or "Plate"
    cleaned = cleaned[:31]
    candidate = cleaned
    idx = 2
    while candidate.lower() in used:
        suffix = f"_{idx}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        idx += 1
    used.add(candidate.lower())
    return candidate


def as_int_col(val: Any) -> Optional[int]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        return int(val) if val.is_integer() else None
    s = str(val).strip()
    if re.fullmatch(r"\d+(\.0+)?", s):
        return int(float(s))
    return None


def as_row_letter(val: Any) -> Optional[str]:
    if val is None:
        return None
    s = str(val).strip().upper()
    return s if s in ROWS else None


def parse_cell_fluor(val: Any) -> Tuple[Optional[float], str]:
    if val is None:
        return None, "EMPTY"
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        f = float(val)
        return (f, "NUM") if math.isfinite(f) else (None, "NON_NUM")
    s = str(val).strip()
    if not s:
        return None, "EMPTY"
    if re.fullmatch(r"(over|overflow|saturated|high|max)", s, flags=re.IGNORECASE):
        return None, "OVER"
    try:
        f = float(s.replace(",", ""))
        return (f, "NUM") if math.isfinite(f) else (None, "NON_NUM")
    except ValueError:
        return None, "NON_NUM"


# ---------------------------------------------------------------------------
# 文件读取：优先使用 openpyxl；若未安装，则使用纯标准库解析 .xlsx XML
# ---------------------------------------------------------------------------

def _col_letters_to_index(col_str: str) -> int:
    idx = 0
    for ch in col_str:
        if ch.isalpha():
            idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def _read_xlsx_stdlib(path: Path) -> List[Tuple[str, List[List[Any]]]]:
    """纯 Python 标准库读取 .xlsx，不依赖 openpyxl/pandas。"""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_pkg_rel = "http://schemas.openxmlformats.org/package/2006/relationships"

    sheets_out: List[Tuple[str, List[List[Any]]]] = []
    with zipfile.ZipFile(path, "r") as zf:
        name_map = {n.replace("\\", "/").lstrip("/").lower(): n for n in zf.namelist()}

        def _zip_has(entry: str) -> bool:
            return entry.replace("\\", "/").lstrip("/").lower() in name_map

        def _zip_read(entry: str) -> bytes:
            return zf.read(name_map[entry.replace("\\", "/").lstrip("/").lower()])

        shared_strings: List[str] = []
        if _zip_has("xl/sharedStrings.xml"):
            ss_root = ET.fromstring(_zip_read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{{{ns_main}}}si"):
                text = "".join(t.text or "" for t in si.iter(f"{{{ns_main}}}t"))
                shared_strings.append(text)

        rel_map: Dict[str, str] = {}
        if _zip_has("xl/_rels/workbook.xml.rels"):
            rels_root = ET.fromstring(_zip_read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root.findall(f"{{{ns_pkg_rel}}}Relationship"):
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").replace("\\", "/")
                if target.startswith("/"):
                    target = target.lstrip("/")
                else:
                    target = posixpath.normpath(posixpath.join("xl", target))
                rel_map[rid] = target

        wb_root = ET.fromstring(_zip_read("xl/workbook.xml"))
        sheet_entries: List[Tuple[str, str]] = []
        for s_elem in wb_root.findall(f".//{{{ns_main}}}sheet"):
            sname = s_elem.attrib.get("name", "Sheet1")
            rid = s_elem.attrib.get(f"{{{ns_rel}}}id", "")
            if not rid:
                for ak, av in s_elem.attrib.items():
                    if ak.endswith("}id") or ak == "id":
                        rid = av
                        break
            target = rel_map.get(rid, "")
            if target and _zip_has(target):
                sheet_entries.append((sname, target))

        for sname, target in sheet_entries:
            s_root = ET.fromstring(_zip_read(target))
            row_map: Dict[int, Dict[int, Any]] = {}
            max_row = 0
            max_col = 0
            cur_row_idx = 0

            for row_elem in s_root.findall(f".//{{{ns_main}}}sheetData/{{{ns_main}}}row"):
                r_attr = row_elem.attrib.get("r")
                row_idx = int(r_attr) - 1 if r_attr and r_attr.isdigit() else cur_row_idx
                cur_row_idx = row_idx + 1
                cells_dict = row_map.setdefault(row_idx, {})
                cur_col_idx = 0

                for c_elem in row_elem.findall(f"{{{ns_main}}}c"):
                    ref = c_elem.attrib.get("r", "")
                    m_ref = re.match(r"([A-Za-z]+)", ref)
                    col_idx = _col_letters_to_index(m_ref.group(1)) if m_ref else cur_col_idx
                    cur_col_idx = col_idx + 1

                    c_type = c_elem.attrib.get("t", "")
                    val: Any = None
                    if c_type == "s":
                        v_elem = c_elem.find(f"{{{ns_main}}}v")
                        if v_elem is not None and v_elem.text is not None:
                            s_idx = int(v_elem.text)
                            val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                    elif c_type == "inlineStr":
                        is_elem = c_elem.find(f"{{{ns_main}}}is")
                        if is_elem is not None:
                            val = "".join(t.text or "" for t in is_elem.iter(f"{{{ns_main}}}t"))
                    else:
                        v_elem = c_elem.find(f"{{{ns_main}}}v")
                        if v_elem is not None and v_elem.text is not None:
                            raw_t = v_elem.text
                            if c_type in ("str", "e"):
                                val = raw_t
                            elif c_type == "b":
                                val = raw_t == "1"
                            else:
                                try:
                                    f = float(raw_t)
                                    val = int(f) if f.is_integer() and "." not in raw_t and "e" not in raw_t.lower() else f
                                except ValueError:
                                    val = raw_t

                    if val is not None:
                        cells_dict[col_idx] = val
                        max_row = max(max_row, row_idx + 1)
                        max_col = max(max_col, col_idx + 1)

            grid: List[List[Any]] = []
            for r in range(max_row):
                cells_dict = row_map.get(r, {})
                grid.append([cells_dict.get(c, None) for c in range(max_col)])
            sheets_out.append((sname, grid))

    return sheets_out


def read_file_sheets(path: Path) -> List[Tuple[str, List[List[Any]]]]:
    ext = path.suffix.lower()
    if ext == ".xlsx":
        if HAS_OPENPYXL:
            wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
            try:
                out: List[Tuple[str, List[List[Any]]]] = []
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    grid = [list(row) for row in ws.iter_rows(values_only=True)]
                    out.append((sname, grid))
                return out
            finally:
                wb.close()
        return _read_xlsx_stdlib(path)

    if ext == ".xls":
        try:
            import xlrd  # type: ignore
        except ImportError as exc:
            raise ImportError("读取旧版 .xls 需要 xlrd（请运行 `pip install xlrd` 或先转为 .xlsx）") from exc
        book = xlrd.open_workbook(str(path))
        return [(s.name, [s.row_values(r) for r in range(s.nrows)]) for s in book.sheets()]

    if ext in {".csv", ".tsv", ".txt"}:
        content = None
        for enc in ("utf-8-sig", "utf-8", "gb18030", "latin1"):
            try:
                content = path.read_text(encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if content is None:
            raise ValueError(f"无法解码文本文件: {path}")

        lines = content.splitlines()
        if ext == ".csv":
            delimiter = ","
        else:
            sample = "\n".join(lines[:30])
            if "\t" in sample:
                delimiter = "\t"
            elif "," in sample:
                delimiter = ","
            else:
                delimiter = None

        grid_txt: List[List[Any]] = []
        if delimiter is not None:
            reader = csv.reader(lines, delimiter=delimiter)
            for row in reader:
                grid_txt.append(row)
        else:
            for line in lines:
                grid_txt.append(line.strip().split() if line.strip() else [])
        return [(path.stem, grid_txt)]

    return []


# ---------------------------------------------------------------------------
# 智能识别 96 孔板矩阵与 Tecan Spark 元数据
# ---------------------------------------------------------------------------

def _cell_at(grid: List[List[Any]], r: int, c: int) -> Any:
    if 0 <= r < len(grid) and 0 <= c < len(grid[r]):
        return grid[r][c]
    return None


def _extract_metadata(grid: List[List[Any]], start_r: int, end_r: int) -> Dict[str, str]:
    meta: Dict[str, str] = {}
    targets = {
        "start time": "Start_Time",
        "temperature": "Temp",
        "gain": "Gain",
        "mode": "Mode",
        "name": "Label_Name",
        "excitation wavelength": "Excitation",
        "emission wavelength": "Emission",
        "plate": "Plate_Type",
    }
    saw_plate_layout = False
    for r in range(max(0, start_r), min(len(grid), end_r)):
        row = grid[r]
        non_empty = [(i, str(v).strip()) for i, v in enumerate(row) if v is not None and str(v).strip() != ""]
        if not non_empty:
            continue
        key_raw = non_empty[0][1].rstrip(":").lower()
        if key_raw == "plate layout":
            saw_plate_layout = True
            continue
        if len(non_empty) < 2:
            continue
        if key_raw in targets:
            meta_key = targets[key_raw]
            val_str = " ".join(v for _, v in non_empty[1:])
            meta[meta_key] = val_str
    if saw_plate_layout and not any(k in meta for k in ("Mode", "Start_Time", "Gain")):
        meta["_is_plate_layout"] = "1"
    return meta


def _match_plate_header(grid: List[List[Any]], r: int) -> Optional[Tuple[int, int, str]]:
    """
    检查第 r 行是否为 1..12 列标题且紧随其后的 r+1..r+8 行为 A..H。
    返回 (row_label_col, first_data_col, header_label) 或 None。
    """
    if r + 8 >= len(grid):
        return None
    row = grid[r]
    if len(row) < 12:
        return None

    # 尝试所有可能的起始列，查找连续 1..12
    for col_start in range(0, len(row) - 11):
        cols_ok = True
        for offset in range(12):
            if as_int_col(_cell_at(grid, r, col_start + offset)) != offset + 1:
                cols_ok = False
                break
        if not cols_ok:
            continue

        # 情况 1 (最常见): 标题行 [label, 1..12]，数据行 [A..H, v1..v12] -> label 在 col_start - 1
        if col_start >= 1:
            rows_ok = all(as_row_letter(_cell_at(grid, r + 1 + i, col_start - 1)) == ROWS[i] for i in range(8))
            if rows_ok:
                raw_lbl = _cell_at(grid, r, col_start - 1)
                lbl = "" if raw_lbl is None else str(raw_lbl).strip()
                return col_start - 1, col_start, lbl

        # 情况 2 (无左上角占位符的 TSV/CSV): 标题行 [1..12] 在 col_start..col_start+11，数据行 [A..H] 在 col_start
        rows_ok_shifted = all(as_row_letter(_cell_at(grid, r + 1 + i, col_start)) == ROWS[i] for i in range(8))
        if rows_ok_shifted:
            return col_start, col_start + 1, ""

    return None


def extract_plates_from_file(path: Path, name_mode: str = "auto") -> List[PlateRaw]:
    sheets = read_file_sheets(path)
    file_stem = path.stem

    # 先找出每个 sheet 里的所有板块
    sheet_blocks: List[Tuple[str, List[Tuple[int, int, int, str, Dict[str, str]]]]] = []
    for sname, grid in sheets:
        if sname in {"QC_Summary", "All_Samples_Long"}:
            continue
        blocks = []
        r = 0
        prev_end = 0
        while r < len(grid) - 8:
            match = _match_plate_header(grid, r)
            if match is not None:
                label_col, data_col, header_lbl = match
                meta = _extract_metadata(grid, prev_end, r)
                # 跳过 Tecan Spark 前置的 Plate layout 占位矩阵（如全为 None 或标记为 Plate layout 且无数值读数）
                numeric_or_over = 0
                for i in range(8):
                    for j in range(12):
                        _, st = parse_cell_fluor(_cell_at(grid, r + 1 + i, data_col + j))
                        if st in ("NUM", "OVER"):
                            numeric_or_over += 1
                if not meta.get("_is_plate_layout") and numeric_or_over > 0:
                    blocks.append((r, label_col, data_col, header_lbl, meta))
                prev_end = r + 9
                r += 9
            else:
                r += 1
        if blocks:
            sheet_blocks.append((sname, blocks))

    plates: List[PlateRaw] = []
    multi_sheet = len(sheet_blocks) > 1

    for sname, blocks in sheet_blocks:
        # 从原始 sheets 中取回对应 grid
        grid = next(g for sn, g in sheets if sn == sname)
        multi_block = len(blocks) > 1
        for b_idx, (r, _label_col, data_col, header_lbl, meta) in enumerate(blocks, start=1):
            values: Dict[Tuple[str, int], Any] = {}
            for i, row_letter in enumerate(ROWS):
                for j, col_num in enumerate(COLS):
                    values[(row_letter, col_num)] = _cell_at(grid, r + 1 + i, data_col + j)

            is_valid_cell_lbl = header_lbl.lower() not in PLACEHOLDER_LABELS
            spark_label = meta.get("Label_Name", "").strip()
            is_valid_spark_lbl = bool(spark_label) and not GENERIC_SPARK_LABEL_RE.match(spark_label)
            fallback_file_name = f"{file_stem}_{sname}" if multi_sheet else file_stem
            if multi_block:
                fallback_file_name = f"{fallback_file_name}_P{b_idx}"

            name_source = "file"
            if name_mode == "filename":
                pname = fallback_file_name
                name_source = "file"
            elif name_mode == "cell":
                if is_valid_cell_lbl:
                    pname = header_lbl
                    name_source = "cell"
                elif is_valid_spark_lbl:
                    pname = spark_label
                    name_source = "label"
                else:
                    pname = fallback_file_name
                    name_source = "file"
            else:  # auto
                if is_valid_cell_lbl:
                    pname = header_lbl
                    name_source = "cell"
                elif is_valid_spark_lbl:
                    pname = spark_label
                    name_source = "label"
                elif multi_sheet and sname.lower() not in GENERIC_SHEET_NAMES:
                    pname = f"{sname}_P{b_idx}" if multi_block else sname
                    name_source = "sheet"
                else:
                    pname = fallback_file_name
                    name_source = "file"

            plates.append(
                PlateRaw(
                    plate_name=pname,
                    source_file=path.name,
                    sheet_name=sname,
                    values=values,
                    metadata=meta,
                    fallback_file_name=fallback_file_name,
                    name_source=name_source,
                )
            )
    return plates


# ---------------------------------------------------------------------------
# 浓度换算与质控
# ---------------------------------------------------------------------------

def convert_plate(
    plate: PlateRaw,
    blank_wells: Sequence[Tuple[str, int]],
    std_wells: Sequence[Tuple[str, int]],
    std_conc: float,
    std_vol: float,
    sample_vol: float,
    min_assay_ng: float,
    min_s1_s0_ratio: float,
    decimals: int,
    clip_zero: bool,
    fill_std_mean: bool,
    target_conc: Optional[float],
    target_vol: Optional[float],
    min_pipette_vol: float,
) -> PlateResult:
    factor = (std_vol * std_conc) / sample_vol
    lower_linear_conc = min_assay_ng / sample_vol
    blank_set = set(blank_wells)
    std_set = set(std_wells)

    blank_vals: List[float] = []
    std_vals: List[float] = []
    qc_notes: List[str] = []

    for w in blank_wells:
        v, st = parse_cell_fluor(plate.values.get(w))
        if st == "NUM" and v is not None:
            blank_vals.append(v)
        else:
            qc_notes.append(f"S0({w[0]}{w[1]})={st}")

    for w in std_wells:
        v, st = parse_cell_fluor(plate.values.get(w))
        if st == "NUM" and v is not None:
            std_vals.append(v)
        else:
            qc_notes.append(f"S1({w[0]}{w[1]})={st}")

    s0_rfu = statistics.mean(blank_vals) if blank_vals else None
    s1_rfu = statistics.mean(std_vals) if std_vals else None
    s1_s0_ratio: Optional[float] = None

    curve_valid = True
    if s0_rfu is None or s1_rfu is None:
        curve_valid = False
        qc_status = "ERROR: Standard missing/OVER" + (f" ({'; '.join(qc_notes)})" if qc_notes else "")
    elif s1_rfu <= s0_rfu:
        curve_valid = False
        qc_status = f"ERROR: S1({s1_rfu:.1f}) <= S0({s0_rfu:.1f})"
    else:
        s1_s0_ratio = (s1_rfu / s0_rfu) if s0_rfu > 0 else float("inf")
        warns: List[str] = []
        if qc_notes:
            warns.extend(qc_notes)
        if s0_rfu < 0:
            warns.append(f"S0<0 ({s0_rfu:.1f})")
        elif s1_s0_ratio < min_s1_s0_ratio:
            warns.append(f"Low S1/S0 ({s1_s0_ratio:.1f} < {min_s1_s0_ratio:g})")
        if len(std_vals) >= 2 and statistics.mean(std_vals) > 0:
            cv = statistics.stdev(std_vals) / statistics.mean(std_vals) * 100.0
            if cv > 15.0:
                warns.append(f"S1_CV={cv:.1f}%")
        qc_status = f"WARN: {'; '.join(warns)}" if warns else "PASS"

    conc_matrix: Dict[Tuple[str, int], Optional[float]] = {}
    status_matrix: Dict[Tuple[str, int], str] = {}
    long_rows: List[Dict[str, Any]] = []
    valid_concs: List[float] = []
    low_or_neg_cnt = 0
    below_linear_cnt = 0
    above_std_cnt = 0
    over_cnt = 0

    # 第一遍：计算其余 94 个有效样本孔浓度
    for row_letter in ROWS:
        for col_num in COLS:
            key = (row_letter, col_num)
            raw_val = plate.values.get(key)
            num_val, raw_st = parse_cell_fluor(raw_val)

            conc_rounded: Optional[float] = None
            status = "OK"

            if key in blank_set:
                status = "STD_S0"
            elif key in std_set:
                status = "STD_S1"
            elif raw_st == "OVER":
                status = "OVER"
                over_cnt += 1
            elif raw_st != "NUM" or num_val is None:
                status = raw_st
            elif not curve_valid or s0_rfu is None or s1_rfu is None:
                status = "CURVE_ERROR"
            else:
                conc = (num_val - s0_rfu) / (s1_rfu - s0_rfu) * factor
                if clip_zero and conc < 0:
                    conc = 0.0
                conc_rounded = round(conc, decimals)
                valid_concs.append(conc_rounded)
                if conc <= 0:
                    status = "LOW_OR_NEG"
                    low_or_neg_cnt += 1
                elif conc < lower_linear_conc:
                    status = "BELOW_LINEAR"
                    below_linear_cnt += 1
                elif conc > factor:
                    status = "ABOVE_STD"
                    above_std_cnt += 1
                else:
                    status = "OK"

            conc_matrix[key] = conc_rounded
            status_matrix[key] = status

    # 若启用整板均值填充，则将 94 个有效样本均值填入 S0/S1 孔位
    plate_mean: Optional[float] = round(statistics.mean(valid_concs), decimals) if valid_concs else None
    if fill_std_mean and plate_mean is not None:
        for w in blank_wells:
            conc_matrix[w] = plate_mean
        for w in std_wells:
            conc_matrix[w] = plate_mean

    # 第二遍：构建长表与均一化稀释列（包含已均值填充的 S0/S1 孔）
    for row_letter in ROWS:
        for col_num in COLS:
            key = (row_letter, col_num)
            well_id = f"{row_letter}{col_num}"
            raw_val = plate.values.get(key)
            num_val, raw_st = parse_cell_fluor(raw_val)
            conc_rounded = conc_matrix[key]
            status = status_matrix[key]
            is_std_imputed = fill_std_mean and plate_mean is not None and status in {"STD_S0", "STD_S1"}

            row_record: Dict[str, Any] = {
                "Plate": plate.plate_name,
                "Well": well_id,
                "Row": row_letter,
                "Col": col_num,
                "Fluorescence": num_val if raw_st == "NUM" else (raw_val if raw_val is not None else ""),
                "Conc_ng_uL": conc_rounded if conc_rounded is not None else "",
                "Status": f"{status}_MEAN" if is_std_imputed else status,
                "Source_File": plate.source_file,
            }

            if target_conc is not None and target_vol is not None:
                dna_ul: Any = ""
                water_ul: Any = ""
                dilute_note = ""
                if conc_rounded is not None:
                    if conc_rounded <= 0:
                        dilute_note = "LOW_OR_NEG"
                    else:
                        need_dna = (target_conc * target_vol) / conc_rounded
                        if need_dna > target_vol:
                            dna_ul = round(target_vol, 2)
                            water_ul = 0.0
                            dilute_note = f"CONC_BELOW_TARGET(<{target_conc:g})"
                        elif need_dna < min_pipette_vol:
                            dna_ul = round(need_dna, 2)
                            water_ul = round(target_vol - need_dna, 2)
                            dilute_note = f"PRE_DILUTE(<{min_pipette_vol:g}uL)"
                        else:
                            dna_ul = round(need_dna, 2)
                            water_ul = round(target_vol - need_dna, 2)
                            dilute_note = "OK"
                row_record[f"DNA_uL_for_{target_conc:g}ng_uL"] = dna_ul
                row_record[f"Water_uL_total_{target_vol:g}uL"] = water_ul
                row_record["Dilute_Note"] = dilute_note

            long_rows.append(row_record)

    summary = {
        "Plate": plate.plate_name,
        "Source_File": plate.source_file,
        "Sheet_Name": plate.sheet_name,
        "S0_RFU": round(s0_rfu, 2) if s0_rfu is not None else "",
        "S1_RFU": round(s1_rfu, 2) if s1_rfu is not None else "",
        "S1_S0_Ratio": round(s1_s0_ratio, 1) if (s1_s0_ratio is not None and math.isfinite(s1_s0_ratio)) else "",
        "Factor": round(factor, 4),
        "Gain": plate.metadata.get("Gain", ""),
        "Temp": plate.metadata.get("Temp", ""),
        "Start_Time": plate.metadata.get("Start_Time", ""),
        "Valid_Samples": len(valid_concs),
        "Mean_ng_uL": round(statistics.mean(valid_concs), decimals) if valid_concs else "",
        "Median_ng_uL": round(statistics.median(valid_concs), decimals) if valid_concs else "",
        "Min_ng_uL": round(min(valid_concs), decimals) if valid_concs else "",
        "Max_ng_uL": round(max(valid_concs), decimals) if valid_concs else "",
        "Low_Or_Neg": low_or_neg_cnt,
        "Below_Linear": below_linear_cnt,
        "Above_Std": above_std_cnt,
        "OVER_Count": over_cnt,
        "QC_Status": qc_status,
    }

    return PlateResult(
        plate_name=plate.plate_name,
        source_file=plate.source_file,
        sheet_name=plate.sheet_name,
        metadata=plate.metadata,
        s0_rfu=s0_rfu,
        s1_rfu=s1_rfu,
        s1_s0_ratio=s1_s0_ratio,
        factor=factor,
        qc_status=qc_status,
        conc_matrix=conc_matrix,
        raw_matrix=plate.values,
        status_matrix=status_matrix,
        long_rows=long_rows,
        summary=summary,
    )


# ---------------------------------------------------------------------------
# 输出：CSV / TSV (零依赖) + 带配色高亮的多 Sheet Excel (需 openpyxl)
# ---------------------------------------------------------------------------

def write_csv(path: Path, rows: List[Dict[str, Any]]) -> None:
    if not rows:
        return
    fieldnames = list(rows[0].keys())
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def write_matrices_tsv(path: Path, results: List[PlateResult], decimals: int = 2) -> None:
    """零依赖文本矩阵输出：所有板的 8x12 浓度矩阵拼接到一个 TSV 文件，方便直接贴回 Excel。"""
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, delimiter="\t")
        for idx, res in enumerate(results):
            if idx > 0:
                writer.writerow([])
            writer.writerow([res.plate_name] + [str(c) for c in COLS])
            for r_let in ROWS:
                row_out = [r_let]
                for c_num in COLS:
                    st = res.status_matrix[(r_let, c_num)]
                    val = res.conc_matrix[(r_let, c_num)]
                    if st == "OVER":
                        row_out.append("OVER")
                    elif val is None:
                        row_out.append("")
                    else:
                        row_out.append(f"{val:.{decimals}f}")
                writer.writerow(row_out)


def _auto_fit_columns(ws, min_width: int = 8, max_width: int = 32) -> None:
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, min(ws.max_row, 500) + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v is not None:
                s = str(v)
                max_len = max(max_len, len(s))
        ws.column_dimensions[get_column_letter(col_idx)].width = max(min_width, min(max_width, max_len + 3))


def write_excel(
    path: Path,
    results: List[PlateResult],
    blank_spec: str,
    std_spec: str,
    decimals: int,
) -> None:
    wb = openpyxl.Workbook()
    used_sheets: set = {"qc_summary", "all_samples_long"}

    # 样式定义
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    plate_hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    plate_hdr_font = Font(color="1F4E78", bold=True, size=11)
    pass_fill = PatternFill("solid", fgColor="E2EFDA")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    err_fill = PatternFill("solid", fgColor="FCE4D6")
    neg_fill = PatternFill("solid", fgColor="FFF2CC")
    below_fill = PatternFill("solid", fgColor="FFF9E6")
    above_fill = PatternFill("solid", fgColor="FCE4D6")
    over_fill = PatternFill("solid", fgColor="F4B084")
    std_fill = PatternFill("solid", fgColor="EDEDED")
    note_font = Font(color="595959", size=10)
    thin = Side(border_style="thin", color="D9D9D9")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    num_fmt = "0." + ("0" * decimals) if decimals > 0 else "0"

    # 1) QC_Summary Sheet
    ws_qc = wb.active
    ws_qc.title = "QC_Summary"
    qc_headers = list(results[0].summary.keys())
    ws_qc.append(qc_headers)
    for col_idx in range(1, len(qc_headers) + 1):
        cell = ws_qc.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border_all

    for r_idx, res in enumerate(results, start=2):
        ws_qc.append([res.summary[k] for k in qc_headers])
        qc_val = str(res.summary["QC_Status"])
        for c_idx in range(1, len(qc_headers) + 1):
            cell = ws_qc.cell(row=r_idx, column=c_idx)
            cell.border = border_all
            if c_idx == len(qc_headers):
                if qc_val.startswith("PASS"):
                    cell.fill = pass_fill
                elif qc_val.startswith("WARN"):
                    cell.fill = warn_fill
                else:
                    cell.fill = err_fill
    ws_qc.freeze_panes = "A2"
    ws_qc.auto_filter.ref = ws_qc.dimensions
    _auto_fit_columns(ws_qc)

    # 2) All_Samples_Long Sheet
    ws_long = wb.create_sheet(title="All_Samples_Long")
    all_long = [row for res in results for row in res.long_rows]
    long_headers = list(all_long[0].keys())
    ws_long.append(long_headers)
    for col_idx in range(1, len(long_headers) + 1):
        cell = ws_long.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
    for row in all_long:
        ws_long.append([row[k] for k in long_headers])
    ws_long.freeze_panes = "A2"
    ws_long.auto_filter.ref = ws_long.dimensions
    _auto_fit_columns(ws_long, max_width=24)

    # 3) 每块板单独一个 8x12 矩阵 Sheet
    for res in results:
        sname = sanitize_sheet_name(res.plate_name, used_sheets)
        ws = wb.create_sheet(title=sname)

        # Row 1: 板名 + 1..12
        c0 = ws.cell(row=1, column=1, value=res.plate_name)
        c0.fill = plate_hdr_fill
        c0.font = plate_hdr_font
        c0.alignment = center
        c0.border = border_all
        for col_num in COLS:
            cell = ws.cell(row=1, column=col_num + 1, value=col_num)
            cell.fill = plate_hdr_fill
            cell.font = plate_hdr_font
            cell.alignment = center
            cell.border = border_all

        # Rows 2..9: A..H
        for r_i, r_let in enumerate(ROWS, start=2):
            rh = ws.cell(row=r_i, column=1, value=r_let)
            rh.fill = plate_hdr_fill
            rh.font = plate_hdr_font
            rh.alignment = center
            rh.border = border_all

            for col_num in COLS:
                st = res.status_matrix[(r_let, col_num)]
                val = res.conc_matrix[(r_let, col_num)]
                cell = ws.cell(row=r_i, column=col_num + 1)
                cell.alignment = center
                cell.border = border_all

                if st == "OVER":
                    cell.value = "OVER"
                    cell.fill = over_fill
                elif st in {"STD_S0", "STD_S1"}:
                    cell.fill = std_fill
                    if val is not None:
                        cell.value = val
                        cell.number_format = num_fmt
                    else:
                        cell.value = None
                elif val is not None:
                    cell.value = val
                    cell.number_format = num_fmt
                    if st == "LOW_OR_NEG":
                        cell.fill = neg_fill
                    elif st == "BELOW_LINEAR":
                        cell.fill = below_fill
                    elif st == "ABOVE_STD":
                        cell.fill = above_fill

        # 行 11 起附带质控与标准品摘要（不影响 1~9 行的标准 96 孔矩阵结构）
        s0_txt = f"{res.s0_rfu:.1f}" if res.s0_rfu is not None else "NA"
        s1_txt = f"{res.s1_rfu:.1f}" if res.s1_rfu is not None else "NA"
        ratio_txt = f"{res.s1_s0_ratio:.1f}" if (res.s1_s0_ratio is not None and math.isfinite(res.s1_s0_ratio)) else "NA"
        info_lines = [
            f"Source: {res.source_file} (Sheet: {res.sheet_name}) | Gain: {res.metadata.get('Gain', '-')} | Temp: {res.metadata.get('Temp', '-')}",
            f"S0({blank_spec})={s0_txt} | S1({std_spec})={s1_txt} | S1/S0={ratio_txt} | Factor={res.factor:g} | QC={res.qc_status}",
            "图例: 黄色=<=0(CK/低浓度) | 浅黄=低于线性下限 | 浅红=高于标品S1上限 | 橙红=OVER饱和 | 灰色=标准品孔位(默认以整板均值填充)",
        ]
        for offset, text in enumerate(info_lines, start=11):
            cell = ws.cell(row=offset, column=1, value=text)
            cell.font = note_font

        ws.column_dimensions["A"].width = max(12, min(22, len(res.plate_name) + 3))
        for col_num in COLS:
            ws.column_dimensions[get_column_letter(col_num + 1)].width = 10

    wb.save(path)


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def collect_input_files(input_path: Path, recursive: bool, output_dir: Path) -> List[Path]:
    if input_path.is_file():
        return [input_path]
    if not input_path.is_dir():
        raise FileNotFoundError(f"输入路径不存在: {input_path}")

    iterator = input_path.rglob("*") if recursive else input_path.iterdir()
    out_resolved = output_dir.resolve()
    files: List[Path] = []
    for p in iterator:
        if not p.is_file():
            continue
        if p.name.startswith(".") or p.name.startswith("~$"):
            continue
        if p.suffix.lower() not in SUPPORTED_EXTS:
            continue
        # 避免把上次的输出目录里的结果表当成输入重新读取
        try:
            if out_resolved in p.resolve().parents:
                continue
        except OSError:
            pass
        if p.name in {
            "DNA_Concentration_Results.xlsx",
            "DNA_Concentration_Long.csv",
            "QC_Summary.csv",
            "DNA_Concentration_Matrices.tsv",
        }:
            continue
        files.append(p)

    files.sort(key=lambda x: natural_sort_key(str(x.relative_to(input_path))))
    return files


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="批量将 96 孔酶标仪 (Tecan Spark 等) Qubit dsDNA 荧光值表格换算为 DNA 浓度 (ng/uL)。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument("-i", "--input", default=INPUT_DIR, help="输入文件夹路径（或单个 .xlsx/.csv/.tsv 文件），默认读取脚本顶部 INPUT_DIR")
    p.add_argument("-o", "--output", default=OUTPUT_DIR, help="输出的新文件夹路径（不存在会自动创建），默认读取脚本顶部 OUTPUT_DIR")
    p.add_argument("--recursive", dest="recursive", action="store_true", default=RECURSIVE, help="递归扫描子目录中的表格文件")
    p.add_argument("--no-recursive", dest="recursive", action="store_false", help="关闭递归扫描子目录")

    p.add_argument("--kit", choices=["br", "hs"], default=KIT, help="试剂盒预设: br (S1=100 ng/uL) 或 hs (S1=10 ng/uL)")
    p.add_argument("--std-conc", type=float, default=None, help="覆盖标准品 S1 原始浓度 (ng/uL)")
    p.add_argument("--std-vol", type=float, default=None, help="覆盖标准品加入体积 (uL)")
    p.add_argument("--sample-vol", type=float, default=SAMPLE_VOL, help="样品 DNA 加入体积 (uL)")
    p.add_argument("--blank-well", default=BLANK_WELL, help="标准品 S0 (0 ng/uL) 孔位，支持重复孔如 G11,G12")
    p.add_argument("--std-well", default=STD_WELL, help="标准品 S1 孔位，支持重复孔如 H11,H12")

    p.add_argument("--name-from", choices=["auto", "filename", "cell"], default="auto",
                   help="板名来源: auto(单元格有自定义名则用单元格，否则用文件名), filename(强制用文件名), cell(优先单元格)")
    p.add_argument("--decimals", type=int, default=2, help="输出浓度保留的小数位数")
    p.add_argument("--fill-std-mean", dest="fill_std_mean", action="store_true", default=FILL_STD_WITH_MEAN,
                   help="用整板其余 94 个有效样本均值填充 S0/S1 孔位（默认开启）")
    p.add_argument("--no-fill-std-mean", dest="fill_std_mean", action="store_false",
                   help="保持 S0/S1 孔位为空，不用整板均值填充")
    p.add_argument("--clip-zero", action="store_true", help="将小于 0 的负浓度截断为 0（默认保留负值便于识别 CK）")
    p.add_argument("--min-ratio", type=float, default=20.0, help="质控报警阈值：S1/S0 最低信噪比")

    p.add_argument("--target-conc", type=float, default=None, help="可选：均一化目标浓度 (ng/uL)，如 10")
    p.add_argument("--target-vol", type=float, default=None, help="可选：均一化目标终体积 (uL)，如 20")
    p.add_argument("--min-pipette-vol", type=float, default=1.0, help="移液器最小精准吸取体积 (uL)，低于此值提示预稀释")
    return p


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if (args.target_conc is None) != (args.target_vol is None):
        parser.error("--target-conc 和 --target-vol 必须同时指定")

    preset = KIT_PRESETS[args.kit]
    std_conc = args.std_conc if args.std_conc is not None else preset["std_conc"]
    std_vol = args.std_vol if args.std_vol is not None else preset["std_vol"]
    min_assay_ng = preset["min_assay_ng"]

    blank_wells = parse_wells(args.blank_well)
    std_wells = parse_wells(args.std_well)

    input_path = Path(args.input).expanduser()
    output_dir = Path(args.output).expanduser()

    if not input_path.exists():
        print(f"[ERROR] 输入路径不存在: {input_path.resolve()}", file=sys.stderr)
        print("  请打开脚本修改顶部的 INPUT_DIR，或在命令行使用 -i 指定实际路径，例如：", file=sys.stderr)
        print("    python3 qubit_batch_calc.py -i /path/to/raw_plates -o /path/to/new_results", file=sys.stderr)
        return 1

    files = collect_input_files(input_path, args.recursive, output_dir)
    if not files:
        print(f"[ERROR] 在 {input_path.resolve()} 中未找到支持的表格文件 ({', '.join(sorted(SUPPORTED_EXTS))})", file=sys.stderr)
        return 1

    all_raw_plates: List[PlateRaw] = []
    skipped_files: List[Tuple[str, str]] = []

    for fpath in files:
        try:
            plates = extract_plates_from_file(fpath, name_mode=args.name_from)
            if not plates:
                skipped_files.append((fpath.name, "未检测到标准 8x12 (A-H x 1-12) 酶标板矩阵"))
            else:
                all_raw_plates.extend(plates)
        except Exception as exc:
            skipped_files.append((fpath.name, f"解析失败: {exc}"))

    if not all_raw_plates:
        print("[ERROR] 未成功提取到任何 96 孔板数据！", file=sys.stderr)
        for fname, reason in skipped_files:
            print(f"  - 跳过 {fname}: {reason}", file=sys.stderr)
        return 1

    # 若多个不同文件共用了同一个仪器 Label_Name（换板时忘了改 SparkControl 里的 Name），自动回退为各自文件名
    if args.name_from == "auto":
        label_files: Dict[str, set] = {}
        for p in all_raw_plates:
            if p.name_source == "label":
                label_files.setdefault(p.plate_name, set()).add(p.source_file)
        for p in all_raw_plates:
            if p.name_source == "label" and len(label_files.get(p.plate_name, set())) > 1:
                p.plate_name = p.fallback_file_name

    # 去重重名板号（保持唯一，防止长表合并混乱）
    seen_names: Dict[str, int] = {}
    for p in all_raw_plates:
        key = p.plate_name
        if key in seen_names:
            seen_names[key] += 1
            p.plate_name = f"{key}_{seen_names[key]}"
        else:
            seen_names[key] = 1

    results: List[PlateResult] = [
        convert_plate(
            plate=p,
            blank_wells=blank_wells,
            std_wells=std_wells,
            std_conc=std_conc,
            std_vol=std_vol,
            sample_vol=args.sample_vol,
            min_assay_ng=min_assay_ng,
            min_s1_s0_ratio=args.min_ratio,
            decimals=args.decimals,
            clip_zero=args.clip_zero,
            fill_std_mean=args.fill_std_mean,
            target_conc=args.target_conc,
            target_vol=args.target_vol,
            min_pipette_vol=args.min_pipette_vol,
        )
        for p in all_raw_plates
    ]

    # 创建输出目录（不存在则自动新建）并写出结果文件
    output_dir.mkdir(parents=True, exist_ok=True)
    output_dir_abs = output_dir.resolve()
    qc_csv = output_dir_abs / "QC_Summary.csv"
    long_csv = output_dir_abs / "DNA_Concentration_Long.csv"
    matrices_tsv = output_dir_abs / "DNA_Concentration_Matrices.tsv"
    xlsx_path = output_dir_abs / "DNA_Concentration_Results.xlsx"

    write_csv(qc_csv, [r.summary for r in results])
    write_csv(long_csv, [row for r in results for row in r.long_rows])
    write_matrices_tsv(matrices_tsv, results, decimals=args.decimals)

    if HAS_OPENPYXL:
        write_excel(xlsx_path, results, args.blank_well, args.std_well, args.decimals)

    # 终端汇总输出
    factor = (std_vol * std_conc) / args.sample_vol
    print(f"=== Qubit 批量换算完成 ({len(results)} 块板 | Kit={args.kit.upper()} | Factor={factor:g}) ===")
    print(f"{'Plate':<18} {'S0(RFU)':>9} {'S1(RFU)':>9} {'S1/S0':>7} {'Median':>8} {'<=0':>5} {'>Std':>5}  QC_Status")
    print("-" * 82)
    for r in results:
        s = r.summary
        print(
            f"{str(s['Plate'])[:18]:<18} "
            f"{str(s['S0_RFU']):>9} "
            f"{str(s['S1_RFU']):>9} "
            f"{str(s['S1_S0_Ratio']):>7} "
            f"{str(s['Median_ng_uL']):>8} "
            f"{str(s['Low_Or_Neg']):>5} "
            f"{str(s['Above_Std']):>5}  "
            f"{s['QC_Status']}"
        )

    if skipped_files:
        print("\n[注意] 以下文件被跳过：")
        for fname, reason in skipped_files:
            print(f"  - {fname}: {reason}")

    print(f"\n输出目录：{output_dir_abs}")
    print("输出文件：")
    if HAS_OPENPYXL:
        print(f"  [Excel 汇总 (分板+长表+QC)] {xlsx_path}")
    else:
        print("  [提示] 当前 Python 未安装 openpyxl，已自动以零依赖模式输出 CSV/TSV；")
        print("         运行 `pip install openpyxl` 后重新执行即可生成带条件高亮的多 Sheet Excel。")
    print(f"  [长表 CSV (便于生信合并)]   {long_csv}")
    print(f"  [质控汇总 CSV]             {qc_csv}")
    print(f"  [96孔矩阵 TSV]             {matrices_tsv}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
