#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MTD to Excel Converter
======================
Converts IBM SPSS Dimensions / Tables ".mtd" documents (XML) into client-ready
Excel tab reports. Batch queue + theme gallery GUI, or CLI.

  GUI :  python MTD_EXCEL.py
  CLI :  python MTD_EXCEL.py input.mtd [output.xlsx]
             [--wave NAME] [--theme NAME] [--multi-sheet]
             [--all-tables] [--extra-sheets] [--keep-text] [--keep-mtd-names]
             [--tables T1,T5,T9] [--list-tables] [--no-groups] [--collapse-groups]
             [--sig-test] [--sig-threshold 5%]

Requirements: Python 3.8+, xlsxwriter   (pip install xlsxwriter)
"""

import getpass
import os
import queue
import math
import re
import shutil
import sys
import tempfile
import threading
import time
import traceback
from datetime import datetime
from functools import lru_cache
try:
    from lxml import etree as ET
except ImportError:
    import xml.etree.ElementTree as ET

try:
    import xlsxwriter
except ImportError:
    xlsxwriter = None

APP_TITLE = "MTD Converter PRO"
APP_BRAND = "KANTAR"
APP_AUTHOR = "Joemar Greta"

# --------------------------------------------------------------------------
# Themes  (header = top banner, accent = sub-header/labels, light = Base row)
# --------------------------------------------------------------------------
THEMES = {
    "Kantar Gold":    {"header": "#000000", "on_header": "#FFFFFF", "accent": "#B79600", "on_accent": "#000000", "light": "#FFF8D2"},
    "Classic Blue":   {"header": "#1F4E78", "on_header": "#FFFFFF", "accent": "#2E75B6", "on_accent": "#FFFFFF", "light": "#DDEBF7"},
    "Amber Line":     {"header": "#C55A11", "on_header": "#FFFFFF", "accent": "#ED7D31", "on_accent": "#FFFFFF", "light": "#FCE4D6"},
    "Aqua Mist":      {"header": "#0E7C7B", "on_header": "#FFFFFF", "accent": "#2E9E9D", "on_accent": "#FFFFFF", "light": "#D6F0EF"},
    "Aurora Mint":    {"header": "#2E7D5B", "on_header": "#FFFFFF", "accent": "#52B788", "on_accent": "#000000", "light": "#D8F3DC"},
    "Berry Current":  {"header": "#7B2D6E", "on_header": "#FFFFFF", "accent": "#B565A7", "on_accent": "#FFFFFF", "light": "#F3D9F0"},
    "Cerulean Drift": {"header": "#0077B6", "on_header": "#FFFFFF", "accent": "#00B4D8", "on_accent": "#000000", "light": "#CAF0F8"},
    "Charcoal Blue":  {"header": "#343A40", "on_header": "#FFFFFF", "accent": "#6C757D", "on_accent": "#FFFFFF", "light": "#E9ECEF"},
    "Onyx Green":     {"header": "#000000", "on_header": "#00FF00", "accent": "#1A1A1A", "on_accent": "#00FF00", "light": "#E8F5E9"},
    "Steel Slate":    {"header": "#44546A", "on_header": "#FFFFFF", "accent": "#8EA9C1", "on_accent": "#000000", "light": "#D6E0EC"},
    "Crimson Edge":   {"header": "#7F1D1D", "on_header": "#FFFFFF", "accent": "#C0392B", "on_accent": "#FFFFFF", "light": "#FADBD8"},
    "Violet Haze":    {"header": "#4A235A", "on_header": "#FFFFFF", "accent": "#8E44AD", "on_accent": "#FFFFFF", "light": "#E8DAEF"},
}
ALIASES = {"gold": "Kantar Gold", "blue": "Classic Blue"}
class ConversionCancelled(Exception):
    pass


SIDE_MODES = {
    "Join (1 col)": "join",
    "Indent (1 col)": "indent",
    "Split (Auto up to 5)": "split_auto",
}

CELL_FILTERS = {
    "As is (All)": "all",
    "Counts only": "counts",
    "Percentage only": "percent",
}

SIG_TYPES = {
    "Point-to-Point Diff": "diff",
    "Z-Test vs. Previous": "z_prev",
    "Dual Z-Test (90% + 95%)": "z_dual",
    "Z-Test vs. Total": "z_total",
    "T-Test vs. Previous (Means)": "t_prev",
}
Z_CRIT = {"90%": 1.64485, "95%": 1.95996, "99%": 2.57583}

SIG_PALETTES = {
    "Teal & Crimson":      ("#0097A7", "#D32F2F"),
    "Emerald & Crimson":   ("#2E7D32", "#C62828"),
    "Forest & Coral Red":  ("#1E8449", "#E74C3C"),
    "Teal & Burnt Orange": ("#00796B", "#D84315"),
    "Royal Blue & Amber":  ("#1565C0", "#EF6C00"),
    "Gold & Charcoal":     ("#B79600", "#455A64"),
}
THEME = THEMES["Kantar Gold"]


def apply_theme(name="Kantar Gold"):
    global THEME
    key = ALIASES.get(str(name).lower(), str(name))
    THEME = THEMES.get(key, THEMES["Kantar Gold"])
    return key


# --------------------------------------------------------------------------
# Format cache
# --------------------------------------------------------------------------
_WB = None
_FMT = {}
BORDERS = {
    None: {},
    "mtd": {"border": 1, "border_color": "#000000"},
    "mtd_top": {"border": 1, "border_color": "#000000", "top": 2, "top_color": "#000000"},
}
WHITE = "#FFFFFF"
BLACK = "#000000"
EXCEL_MAX_ROWS = 1048576          # Excel's hard limit per worksheet
ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")
PCT_RE = re.compile(r"^-?\d+(\.\d+)?%$")
ROW_RC_RE = re.compile(r"[Rr](\d+):(\d+)")
BR_RE = re.compile(r"<\s*br\s*[/\\]?\s*>", re.I)
_AUTO_AXIS_RE = re.compile(r"^(_?custom|b\d+)$", re.I)
_RAW_VAR_RE = re.compile(r"^(?:[a-z]{1,4}_[A-Za-z0-9_]+|[A-Z][A-Z0-9]*_[A-Z0-9_]+)$")


def _clean_axis_alias(ax):
    raw_lbl = (ax.get("label") or "").strip()
    if not raw_lbl:
        return ""
    if _AUTO_AXIS_RE.match(raw_lbl):
        return ""
    clean_lbl = re.sub(r"\.(Coding|Categories)$", "", raw_lbl).strip()
    ax_name = re.sub(r"\.(Coding|Categories)$", "", (ax.get("name") or "").strip())
    ax_mdm = re.sub(r"\.(Coding|Categories)$", "", (ax.get("mdm") or "").strip())
    if clean_lbl and clean_lbl in {ax_name, ax_mdm}:
        return ""
    if _RAW_VAR_RE.match(clean_lbl):
        return ""
    return raw_lbl


_NUM_FMTS = {0: "0", 1: "0.0", 2: "0.00", 3: "0.000", 4: "0.0000"}
_PCT_FMTS = {0: "0%", 1: "0.0%", 2: "0.00%", 3: "0.000%"}
_COL_ATTRS = tuple(f"c{i}" for i in range(1, 2001))
NET_BOLD_TAGS = (
    " - grand net", " - net", " - subsubnet", " - subsubsubnet",
    "-grand net", "-net", "-subsubnet", "-subsubsubnet",
)
STAT_TYPES = {"Mean", "StdDev", "StdErr", "Minimum", "Maximum", "Median",
              "Percentile", "Sum", "Variance", "Range", "Mode", "SumOfSquares",
              "Quartile", "Quantile", "Numeric"}


def fm(size=6, bold=False, color=BLACK, bg=None, border=None, align=None,
       valign=None, wrap=False, nf=None, font="Verdana", indent=0, italic=False,
       rotation=0):
    key = (size, bold, color, bg, border, align, valign, wrap, nf, font, indent, italic, rotation)
    f = _FMT.get(key)
    if f is None:
        d = {"font_name": font, "font_size": size, "font_color": color}
        if bold: d["bold"] = True
        if bg: d["bg_color"] = bg; d["pattern"] = 1
        d.update(BORDERS[border])
        if align: d["align"] = align
        if valign: d["valign"] = valign
        if wrap: d["text_wrap"] = True
        if nf: d["num_format"] = nf
        if indent: d["indent"] = indent
        if italic: d["italic"] = True
        if rotation: d["rotation"] = rotation
        f = _FMT[key] = _WB.add_format(d)
    return f


# --------------------------------------------------------------------------
# Table-sheet typography knobs
# --------------------------------------------------------------------------
TABLE_FONT_BUMP = 3
TABLE_HEIGHT_BUMP = 4
TABLE_COL_WIDTH = 12.7


def tfm(size=6, **kw):
    return fm(size + TABLE_FONT_BUMP, **kw)


def th(height):
    return height + TABLE_HEIGHT_BUMP


# --------------------------------------------------------------------------
# Cell helpers (1-based)
# --------------------------------------------------------------------------
def clean(value):
    if isinstance(value, str):
        if "<" in value:
            value = BR_RE.sub("\n", value)
        return ILLEGAL_RE.sub("", value)
    return value


def put(ws, row, col, value, fmt=None):
    r, c = row - 1, col - 1
    value = clean(value)
    if value is None or value == "":
        ws.write_blank(r, c, None, fmt)
    elif isinstance(value, str):
        ws.write_string(r, c, value[:32000], fmt)
    elif isinstance(value, datetime):
        ws.write_datetime(r, c, value, fmt)
    elif isinstance(value, (int, float)):
        ws.write_number(r, c, value, fmt)
    else:
        ws.write_string(r, c, str(value), fmt)


def merge(ws, r1, c1, r2, c2, value, fmt):
    if r1 == r2 and c1 == c2:
        put(ws, r1, c1, value, fmt)
        return
    ws.merge_range(r1 - 1, c1 - 1, r2 - 1, c2 - 1, clean(value) or "", fmt)


def link(ws, row, col, sheet, cell, text, fmt):
    ws.write_url(row - 1, col - 1, f"internal:'{sheet}'!{cell}", fmt,
                 string=clean(text) or str(sheet))


@lru_cache(maxsize=8192)
def convert_value(raw, convert=True, strip_pct=False):
    if raw is None or raw == "":
        return None, None
    if not convert:
        return raw, None
    s = raw.strip()
    if not s:
        return raw, None
    c0 = s[0]
    if not (c0.isdigit() or c0 == "-"):
        return raw, None
    if s[-1] == "%":
        if PCT_RE.match(s):
            body = s[:-1]
            dot = body.find(".")
            dec = len(body) - dot - 1 if dot != -1 else 0
            if strip_pct:
                nf = _NUM_FMTS.get(dec)
                if nf is None:
                    nf = _NUM_FMTS[dec] = ("0." + "0" * dec) if dec else "0"
                return float(body), nf
            nf = _PCT_FMTS.get(dec)
            if nf is None:
                nf = _PCT_FMTS[dec] = ("0." + "0" * dec + "%") if dec else "0%"
            return float(body) / 100.0, nf
        return raw, None
    if NUM_RE.match(s):
        dot = s.find(".")
        if dot != -1:
            dec = len(s) - dot - 1
            nf = _NUM_FMTS.get(dec)
            if nf is None:
                nf = _NUM_FMTS[dec] = "0." + "0" * dec
            return float(s), nf
        return int(s), "0"
    return raw, None


def safe_sheet_name(name, used):
    name = re.sub(r"[\\/*?:\[\]]", "_", str(name)).strip("'") or "Sheet"
    name = name[:31]
    base, n = name, 2
    while name.lower() in used:
        name = base[: 31 - len(f"_{n}")] + f"_{n}"
        n += 1
    used.add(name.lower())
    return name


def describe_children(node):
    if node is None:
        return ""
    return " | ".join(f"{ch.tag}(" + "; ".join(f"{k}={v}" for k, v in ch.attrib.items()) + ")"
                      for ch in node)


# --------------------------------------------------------------------------
# MTD parsing
# --------------------------------------------------------------------------
def hidden_flags(*attr_dicts):
    as_row = as_col = False
    for d in attr_dicts:
        for k, v in (d or {}).items():
            lk, lv = k.lower(), str(v).strip().lower()
            if "hidden" in lk and lv in ("true", "1", "yes", "-1"):
                if "column" in lk: as_col = True
                elif "row" in lk: as_row = True
                else: as_row = as_col = True
            elif lk in ("visible", "isvisible", "shownontable", "isshown") and lv in ("false", "0", "no"):
                as_row = as_col = True
            elif lk == "display" and lv == "none":
                as_row = as_col = True
    return as_row, as_col


def flatten_elements(elements_node, recurse=True):
    """Flatten <Elements> tree into a list of element dicts (including <SubElements> when recurse=True)."""
    out = []
    def walk(node, depth, parent):
        for el in node.findall("Element"):
            sub = el.find("SubElements")
            out.append({
                "depth": depth, "parent": parent,
                "name": el.get("Name", ""), "mdm": el.get("MdmName", ""),
                "type": el.get("Type", ""), "label": el.get("Label", ""),
                "expression": el.get("Expression", ""),
                "has_cell_values": el.get("HasCellValues", "true").strip().lower() != "false",
                "style_attrs": dict(el.find("Style").attrib) if el.find("Style") is not None else {},
            })
            h_row, h_col = hidden_flags(el.attrib, out[-1]["style_attrs"])
            out[-1]["hidden_side"], out[-1]["hidden_top"] = h_row, h_col
            if recurse and sub is not None:
                walk(sub, depth + 1, el.get("Name", ""))
    if elements_node is not None:
        walk(elements_node, 0, "")
    return out


def build_axis(node, role, inherit_row=False, inherit_col=False, is_top_axis=False):
    # Recurse into SubElements on both side and top axes; choose_mapping's MAP_RULES
    # ("no sub-elements" / "visible, no sub-elements") handles tables where SubElements are unpopulated.
    elements = flatten_elements(node.find("Elements"), recurse=True)
    
    sty = [x.attrib for x in (node.find("Style"),) if x is not None]
    a_row, a_col = hidden_flags(node.attrib, *sty)
    a_row, a_col = a_row or inherit_row, a_col or inherit_col
    for e in elements:
        e["hidden_side"] = e["hidden_side"] or a_row
        e["hidden_top"] = e["hidden_top"] or a_col
    sub_node = node.find("SubAxes")
    subaxes = [build_axis(x, role, a_row, a_col, is_top_axis=is_top_axis) for x in sub_node.findall("Axis")] \
        if sub_node is not None else []
    return {"role": role, "name": node.get("Name", ""), "mdm": node.get("MdmName", ""),
            "label": node.get("Label", ""), "elements": elements, "subaxes": subaxes}


def parse_axes(table):
    axes = []
    axes_node = table.find("Axes")
    if axes_node is None:
        return axes
    axis_nodes = axes_node.findall("Axis")
    
    # FIX: Heuristic to detect Top Axis. Usually the last axis in a cross-tab is the Top/Column axis.
    for idx, top in enumerate(axis_nodes):
        role = top.get("Name", "")
        is_top = (role.lower() == "top") or (idx == len(axis_nodes) - 1 and len(axis_nodes) > 1)
        
        sub_node = top.find("SubAxes")
        leaves = sub_node.findall("Axis") if sub_node is not None else []
        t_row, t_col = hidden_flags(top.attrib)
        
        top_elems = top.find("Elements")
        has_top_elems = top_elems is not None and top_elems.find("Element") is not None
        if not leaves or has_top_elems:
            axes.append(build_axis(top, role, is_top_axis=is_top))
        else:
            for leaf in leaves:
                axes.append(build_axis(leaf, role, t_row, t_col, is_top_axis=is_top))
    return axes


def expand_axis(ax, include_axis_label=False):
    nested = []
    for sub in ax.get("subaxes", []):
        nested += expand_axis(sub, include_axis_label=True)
    out = []
    for e in ax["elements"]:
        is_sub = e["depth"] > 0
        has_cv = e.get("has_cell_values", True)
        if nested:
            for path, hid, sub_flag, sub_cv in nested:
                out.append(([e["label"]] + path, bool(e["hidden_top"] or hid),
                            bool(is_sub or sub_flag), bool(has_cv and sub_cv)))
        else:
            out.append(([e["label"]], bool(e["hidden_top"]), is_sub, has_cv))
    if not ax["elements"]:
        out = nested
    if include_axis_label:
        ax_lbl = _clean_axis_alias(ax)
        if ax_lbl:
            out = [([ax_lbl] + path, hid, sub_flag, has_cv)
                   for path, hid, sub_flag, has_cv in out]
    return out


def expand_side(ax):
    nested = []
    for sub in ax.get("subaxes", []):
        nested += expand_side(sub)
    if not ax["elements"]:
        return nested
    if not nested:
        return list(ax["elements"])
    out = []
    for e in ax["elements"]:
        for sub_e in nested:
            e_path = list(e.get("side_path") or [e.get("label", "")])
            s_path = list(sub_e.get("side_path") or [sub_e.get("label", "")])
            side_path = e_path + s_path
            parts = [x for x in side_path if x]
            is_base = (e.get("type") == "Base" or sub_e.get("type") == "Base")
            out.append({
                "depth": e.get("depth", 0) + sub_e.get("depth", 0),
                "parent": e.get("parent", ""),
                "name": f"{e.get('name', '')}>{sub_e.get('name', '')}",
                "mdm": sub_e.get("mdm") or e.get("mdm", ""),
                "type": "Base" if is_base else (sub_e.get("type") or e.get("type", "")),
                "label": " | ".join(parts),
                "side_path": side_path,
                "expression": sub_e.get("expression") or e.get("expression", ""),
                "has_cell_values": bool(e.get("has_cell_values", True) and sub_e.get("has_cell_values", True)),
                "style_attrs": sub_e.get("style_attrs") or e.get("style_attrs") or {},
                "hidden_side": bool(e.get("hidden_side") or sub_e.get("hidden_side")),
                "hidden_top": bool(e.get("hidden_top") or sub_e.get("hidden_top")),
            })
    return out


def _has_row_value(row):
    for k, v in row.attrib.items():
        if k.startswith("c") and k[1:].isdigit() and str(v).strip() != "":
            return True
    for child in row:
        if (child.text or "").strip() != "" or any((gc.text or "").strip() != "" for gc in child):
            return True
    return False


def _any_row_has_data(node):
    for el in node.iter():
        if el.tag.lower() == "row" and _has_row_value(el):
            return True
    return False


def _has_any_cell_payload(table):
    if _any_row_has_data(table):
        return True
    for el in table.iter():
        tag_l = el.tag.lower()
        if tag_l in ("cell", "cellvalue", "value", "v", "stat", "statistic", "datum", "data", "entry"):
            if (el.text or "").strip():
                return True
            for k, val in el.attrib.items():
                if k.lower() in ("value", "val", "v", "count", "percent", "text") and str(val).strip():
                    return True
    return False


def table_has_data(table):
    cv = table.find("CellValues")
    if cv is not None and _has_any_cell_payload(cv):
        return True
    return _has_any_cell_payload(table)


def parse_cell_items(node):
    return [ci.get("Type", "") for ci in node.findall("CellItem")] if node is not None else []


def parse_cell_values(table, n_items=0):
    cv = table.find("CellValues")
    if cv is None:
        return []
    layers = cv.findall("Layer") or [cv]
    result = []
    for layer in layers:
        data = {}
        rows = layer.findall("row") or [el for el in layer.iter() if el.tag.lower() == "row"]
        for row in rows:
            attrib = row.attrib
            r_str = attrib.get("Row") or attrib.get("row") or attrib.get("Index") or attrib.get("Name") or ""
            r_clean = r_str.strip()
            if len(r_clean) >= 2 and r_clean[0] in ("r", "R") and ":" in r_clean[1:]:
                r_part, _, c_part = r_clean[1:].partition(":")
                try:
                    r_i, c_i = int(r_part), int(c_part)
                except ValueError:
                    continue
            elif ":" in r_clean:
                r_part, _, c_part = r_clean.partition(":")
                try:
                    r_i, c_i = int(r_part), int(c_part)
                except ValueError:
                    continue
            else:
                m_nums = re.findall(r"\d+", r_clean)
                if len(m_nums) >= 2:
                    r_i, c_i = int(m_nums[0]), int(m_nums[1])
                elif len(m_nums) == 1:
                    r_i, c_i = int(m_nums[0]), 1
                else:
                    continue
            get = attrib.get
            col_entries = []
            for ci_num in range(1, 513):
                v = get(f"c{ci_num}")
                if v is not None:
                    col_entries.append((ci_num, v))
            if col_entries:
                c_nums = [cn for cn, _ in col_entries]
                vals = [v for _, v in col_entries]
                if c_nums[0] > 1 or c_nums != list(range(c_nums[0], c_nums[0] + len(c_nums))):
                    # Sparse cN attributes (e.g., c3="42" without c1/c2)
                    if n_items and len(vals) > n_items and len(vals) % n_items == 0:
                        chunks = len(vals) // n_items
                        for cn, cv_val in col_entries:
                            for j in range(chunks):
                                data[(r_i, (c_i - 1) * chunks + (cn - 1) * chunks + j + 1)] = [cv_val]
                    else:
                        for cn, cv_val in col_entries:
                            data[(r_i, (c_i - 1) + cn)] = [cv_val]
                    continue
            else:
                vals = []

            if not vals and len(row):
                for cell in row:
                    ctxt = (cell.text or "").strip()
                    if not ctxt:
                        for ak in ("Value", "value", "Val", "val", "v", "V", "Text", "text", "Count", "Percent"):
                            if ak in cell.attrib and str(cell.attrib[ak]).strip():
                                ctxt = str(cell.attrib[ak]).strip()
                                break
                    if ctxt:
                        vals.append(ctxt)
            if not vals:
                continue
            if n_items and len(vals) > n_items and len(vals) % n_items == 0:
                chunks = len(vals) // n_items
                for j in range(chunks):
                    data[(r_i, (c_i - 1) * chunks + j + 1)] = vals[j * n_items:(j + 1) * n_items]
            else:
                data[(r_i, c_i)] = vals
        result.append(data)
    return result


def parse_properties(node):
    if node is None:
        return []
    return [((p.findtext("name") or "").strip(), (p.findtext("type") or "").strip(),
             p.findtext("value") or "") for p in node.findall("property")]


def parse_annotations(node):
    if node is None:
        return []
    return [(a.get("Position", ""), a.get("Specification", ""), a.get("Text", ""))
            for a in node.findall("Annotation")]


def banner_text(axis):
    alias = _clean_axis_alias(axis)
    if not alias:
        return " "
    if axis["elements"] and not axis.get("subaxes") and all(e["type"] == "Base" for e in axis["elements"]):
        return " "
    return alias


def title_and_base(table, annotations):
    title = (table.get("Description") or "").strip()
    base = ""
    left = next(((s, t) for p, s, t in annotations if p == "LeftHeader"), ("", ""))
    spec, text = left
    lines = [x.strip() for x in re.split(r"<BR\s*/?>|\n", text or "", flags=re.I) if x.strip()]
    if not lines and spec:
        lines = [x.strip() for x in re.sub(r"\{[^}]*\}", "\n", spec).split("\n") if x.strip()]
        lines = [x for x in lines if x.lower().startswith("base:")]
    for ln in lines:
        if ln.lower().startswith("base:"):
            base = ln[5:].strip()
    if not title and lines:
        title = lines[0]
    return title, (base or "Total")


def build_table_info(table):
    axes = parse_axes(table)
    side_axes = [dict(a, elements=expand_side(a)) for a in ([a for a in axes if a["role"].lower() != "top"] or axes[:1])]
    top_axes = [a for a in axes if a["role"].lower() == "top"]
    if not top_axes and len(axes) > 1:
        top_axes = [axes[-1]]
        side_axes = [dict(a, elements=expand_side(a)) for a in axes[:-1]]
        
    side_rows = [e for a in side_axes for e in a["elements"]]
    annots = parse_annotations(table.find("Annotations"))
    title, base_txt = title_and_base(table, annots)
    prepared_for = "Prepared for "
    for pos, spec, text in annots:
        if text:
            if "Prepared for" in text:
                prepared_for = text
                break
            if pos and "Footer" in pos and len(text) > 3 and text != "Prepared for":
                prepared_for = f"Prepared for {text}"
    return {
        "prepared_for": prepared_for,
        "mtd_name": table.get("Name", ""),
        "side_axes": side_axes, "top_axes": top_axes,
        "axes": axes, "side_rows": side_rows,
        "cell_items": parse_cell_items(table.find("CellItems")),
        "layers": parse_cell_values(table, len(parse_cell_items(table.find("CellItems")))),
        "annotations": annots,
        "properties": parse_properties(table.find("Properties")),
        "title": title, "base_text": base_txt,
    }


# --------------------------------------------------------------------------
# ToC and table blocks
# --------------------------------------------------------------------------
MAP_MODES = ("auto", "position", "visible")
MAP_RULES = (
    ("all elements (hidden included)", lambda it: True),
    ("elements with cell values", lambda it: it.get("has_cv", True)),
    ("visible elements only", lambda it: not it["hidden"]),
    ("no sub-elements", lambda it: not it["sub"]),
    ("elements with cell values, no sub-elements", lambda it: it.get("has_cv", True) and not it["sub"]),
    ("visible, no sub-elements", lambda it: not it["hidden"] and not it["sub"]),
)


def choose_mapping(items, n_data, mode="auto"):
    n = len(items)
    n_vis = sum(1 for it in items if not it["hidden"])

    def keys_for(pred):
        keys, k = [], 0
        for it in items:
            if pred(it):
                k += 1
                keys.append(k)
            else:
                keys.append(None)
        return keys, k

    if mode == "position":
        keys = list(range(1, n + 1))
        return keys, "all elements (forced)", \
            (f"data has {n_data} but the table has {n}" if n_data and n_data != n else None)
    if mode == "visible":
        keys, k = keys_for(lambda it: not it["hidden"])
        return keys, "visible elements only (forced)", \
            (f"data has {n_data} but {k} are visible" if n_data and n_data != k else None)
    if not n_data:
        return list(range(1, n + 1)), "auto (empty data)", None
    for name, pred in MAP_RULES:
        keys, k = keys_for(pred)
        if k == n_data:
            return keys, name, None
    # Fallback for mismatch (e.g. 83 data vs 97 XML)
    if n_data < n:
        keys = list(range(1, n_data + 1)) + [None] * (n - n_data)
        return keys, "auto (capped)", f"data={n_data}, all={n}. Capping to data grid size."
    
    n_vis = sum(1 for it in items if not it["hidden"])
    return list(range(1, n + 1)), "all elements (UNVERIFIED)", \
        f"the table has {n} ({n_vis} visible) but the data has {n_data} - no rule matches"


def top_layout(info, layer, hide, omit_hidden, map_mode="auto"):
    leaves = []
    for ai, ax in enumerate(info["top_axes"]):
        for path, hid, sub, has_cv in expand_axis(ax):
            leaves.append({"ax": ai, "path": path, "hidden": bool(hide and hid),
                           "sub": sub, "has_cv": has_cv})
    n_all = len(leaves)
    n_data = max((c for (_, c) in layer), default=0)
    keys, rule, warn = choose_mapping(leaves, n_data if info["top_axes"] else 0, map_mode)
    groups = []
    for ai, ax in enumerate(info["top_axes"]):
        cols = [(keys[i], l["path"], l["hidden"]) for i, l in enumerate(leaves)
                if l["ax"] == ai and keys[i] is not None and not (l["hidden"] and omit_hidden)]
        if cols:
            groups.append((banner_text(ax) if banner_text(ax).strip() else " ", cols))
    if not info["top_axes"]:
        groups, n_all = [(" ", [(1, ["Total"], False)])], 1
    if n_data > n_all:
        groups.append((" ", [(c, [f"Col{c}"], False) for c in range(n_all + 1, n_data + 1)]))
    n_hidden = sum(1 for l in leaves if l["hidden"]) if omit_hidden else 0
    note = None
    if warn:
        note = f"WARNING: {warn}"
    elif rule not in ("auto (position)", "auto (visible)"):
        note = f"data layout = {rule} ({n_data} column(s) stored)"
    report = {"n_all": n_all, "n_vis": sum(1 for l in leaves if not l["hidden"]),
              "n_data": n_data, "rule": rule, "warn": warn}
    return groups, n_all, note, n_hidden, report


def _apply_hidden_columns(ws, first_col, cols, width):
    for k, (_, _, hid) in enumerate(cols):
        if hid:
            ws.set_column(first_col + k - 1, first_col + k - 1, width, None, {"hidden": True})


def _col_name(idx0):
    n, out = idx0 + 1, ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _hex_color(v):
    v = (v or "").strip().lstrip("#")
    return "#" + v.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", v) else None


def _luminance(hex_color):
    h = (hex_color or "").lstrip("#")
    if len(h) != 6:
        return 1.0
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except ValueError:
        return 1.0
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0


def _tint_hex(hex_color, white_ratio=0.78):
    h = (hex_color or "").lstrip("#")
    if len(h) != 6:
        return "#E0E0E0"
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except ValueError:
        return "#E0E0E0"
    r = int(r + (255 - r) * white_ratio)
    g = int(g + (255 - g) * white_ratio)
    b = int(b + (255 - b) * white_ratio)
    return f"#{r:02X}{g:02X}{b:02X}"


def _contrast_text(bg_hex, prefer=None):
    if not bg_hex:
        return prefer or BLACK
    lum = _luminance(bg_hex)
    if prefer:
        if abs(_luminance(prefer) - lum) >= 0.30:
            return prefer
    return BLACK if lum > 0.5 else WHITE


def element_style(e):
    bold = italic = False
    color = bg = None
    for k, v in (e.get("style_attrs") or {}).items():
        lk, lv = k.lower(), (v or "").strip().lower()
        if "bold" in lk and lv not in ("", "false", "0", "normal"): bold = True
        elif "weight" in lk and "bold" in lv: bold = True
        elif "italic" in lk and lv not in ("", "false", "0", "normal"): italic = True
        elif lk.endswith("style") and "italic" in lv: italic = True
        elif ("bgcolor" in lk or "background" in lk) and _hex_color(v): bg = _hex_color(v)
        elif lk.endswith("color") and "bg" not in lk and "back" not in lk and _hex_color(v):
            color = _hex_color(v)
    return bold, italic, color, bg


def write_block(ws, r0, name, info, toc_row, convert_numbers, log, omit_hidden_cols=True,
                group=False, collapsed=False, map_mode="auto", sig_test=False, sig_threshold="Any",
                sig_inc_color="#2E7D32", sig_dec_color="#C62828",
                sig_exclude="Unweighted Base, Weighted Base, Effective Base",
                sig_include_cols="",
                sig_type="diff",
                side_mode="join",
                strip_pct=True,
                cell_filter="all"):
    T = THEME
    hide = True

    def srow(row, height, summary=False):
        opts = {}
        if group and row >= r0 + 2:
            opts["level"] = 1
            if collapsed:
                opts["hidden"] = True
        if summary and group and collapsed:
            opts["collapsed"] = True
        ws.set_row(row - 1, height, None, opts or None)

    layer = info["layers"][0] if info["layers"] else {}
    if len(info["layers"]) > 1:
        log(f"  note: {name} has {len(info['layers'])} layers; only the first is written")
    item_types = info["cell_items"]
    if cell_filter == "counts" and item_types:
        active_indices = [i for i, it in enumerate(item_types) if "count" in it.lower()] or list(range(len(item_types)))
    elif cell_filter == "percent" and item_types:
        active_indices = [i for i, it in enumerate(item_types) if "percent" in it.lower()] or list(range(len(item_types)))
    else:
        active_indices = list(range(max(1, len(item_types))))
    n_items = len(active_indices)

    groups, n_top, note, n_hidden_cols, col_report = top_layout(info, layer, hide, omit_hidden_cols, map_mode)
    if note:
        log(f"  {name}: columns - {note}")

    side_axes = info["side_axes"] or [{"label": "", "name": "", "mdm": "",
                                       "elements": info["side_rows"]}]
    side_cols = 1
    if side_mode == "split_auto":
        max_lvl = max((len(e.get("side_path") or [e["label"]])
                       for ax in side_axes for e in ax["elements"]
                       if not (hide and e["hidden_side"])), default=1)
        side_cols = min(5, max(1, max_lvl))
    elif side_mode.startswith("split_"):
        try:
            side_cols = max(1, min(5, int(side_mode.split("_")[1])))
        except ValueError:
            side_cols = 1
    data_col0 = 2 + side_cols
    info["side_cols"] = side_cols

    vis_cols = [c for _, cols in groups for c in cols]
    col_groups = [(ai, tuple(c[1][:-1])) for ai, (_, cols) in enumerate(groups) for c in cols]
    if isinstance(sig_include_cols, str):
        inc_col_terms = tuple(x.strip().lower() for x in re.split(r"[,;]", sig_include_cols) if x.strip())
    else:
        inc_col_terms = tuple(str(x).strip().lower() for x in (sig_include_cols or ()) if str(x).strip())
    if sig_test and inc_col_terms:
        col_sig_included = [
            any(term in lbl.lower() for lbl in path if lbl for term in inc_col_terms)
            for _, path, _ in vis_cols
        ]
    else:
        col_sig_included = [True] * len(vis_cols)
    last_col = (data_col0 - 1) + len(vis_cols)

    link(ws, r0, 1, "ToC", f"A{toc_row}", "Table of Contents",
         tfm(size=11, color=T["accent"], align="left"))
    put(ws, r0 + 1, 1, info["title"], tfm(size=8))
    put(ws, r0 + 2, 1, f"Base: {info['base_text']}", tfm(size=8))
    srow(r0, th(15.75))
    srow(r0 + 1, th(15.75), summary=True)
    srow(r0 + 2, th(15.75))
    srow(r0 + 3, th(12.75))

    levels = max((len(c[1]) for _, cols in groups for c in cols), default=1)
    if levels > 1:
        keep_lvls = []
        for li in range(levels):
            has_text = any(
                (li - (levels - len(c[1])) >= 0) and bool((c[1][li - (levels - len(c[1]))] or "").strip())
                for _, cols in groups for c in cols
            )
            if has_text or li == levels - 1:
                keep_lvls.append(li)
        if len(keep_lvls) < levels:
            keep_set = set(keep_lvls)
            new_groups = []
            for text, cols in groups:
                new_cols = []
                for key_c, path, hid in cols:
                    d = len(path)
                    new_path = [path[i] for i in range(d) if (levels - d + i) in keep_set]
                    new_cols.append((key_c, new_path or [""], hid))
                new_groups.append((text, new_cols))
            groups = new_groups
            vis_cols = [c for _, cols in groups for c in cols]
            col_groups = [(ai, tuple(c[1][:-1])) for ai, (_, cols) in enumerate(groups) for c in cols]
            levels = len(keep_lvls)
    banner_r = r0 + 4
    srow(banner_r, th(15.75))
    f_ban = tfm(7, bold=True, color=T["on_header"], bg=T["header"], border="mtd",
                align="center", valign="vcenter", wrap=True, nf="@")
    f_lab = tfm(6, bold=True, color=T["on_accent"], bg=T["accent"], border="mtd",
                align="center", valign="vcenter", wrap=True, nf="@")
    for li in range(levels):
        srow(banner_r + 1 + li, th(30 if li == levels - 1 else 15.75))
    c = data_col0
    for text, cols in groups:
        if len(cols) > 1:
            merge(ws, banner_r, c, banner_r, c + len(cols) - 1, text, f_ban)
        else:
            put(ws, banner_r, c, text, f_ban)
        for li in range(levels):
            row = banner_r + 1 + li
            k = 0
            while k < len(cols):
                depth = len(cols[k][1])
                lab_idx = li - (levels - depth)
                if lab_idx < 0:
                    label, key = "", None
                else:
                    label, key = cols[k][1][lab_idx], tuple(cols[k][1][:lab_idx + 1])
                span = 1
                if li < levels - 1 and key is not None:
                    while (k + span < len(cols) and len(cols[k + span][1]) == depth
                           and tuple(cols[k + span][1][:lab_idx + 1]) == key):
                        span += 1
                if span > 1:
                    merge(ws, row, c + k, row, c + k + span - 1, label, f_lab)
                else:
                    put(ws, row, c + k, label, f_lab)
                k += span
        c += len(cols)

    side_axes = info["side_axes"] or [{"label": "", "name": "", "mdm": "",
                                       "elements": info["side_rows"]}]

    all_side = [e for ax in side_axes for e in ax["elements"]]
    n_rows_data = max((r_ for (r_, _) in layer), default=0)
    row_keys, row_rule, row_warn = choose_mapping(
        [{"hidden": bool(e["hidden_side"]), "sub": e["depth"] > 0,
          "has_cv": e.get("has_cell_values", True)} for e in all_side],
        n_rows_data, map_mode)
    if row_warn:
        log(f"  WARNING {name}: rows - {row_warn}")
    elif row_rule != MAP_RULES[0][0]:
        log(f"  {name}: rows - data layout = {row_rule} ({n_rows_data} row(s) stored)")

    r = r0 + 5 + levels
    idx = 0
    base_size = None
    n_hidden_rows = 0
    first_col_key = vis_cols[0][0] if vis_cols else 1

    threshold_val = 0.0
    if sig_test and sig_threshold != "Any":
        try:
            threshold_val = float(sig_threshold.replace("%", ""))
        except ValueError:
            threshold_val = 0.0
    z_crit = Z_CRIT.get(sig_threshold, 1.95996)
    if isinstance(sig_exclude, str):
        excluded_terms = tuple(x.strip().lower() for x in re.split(r"[,;]", sig_exclude) if x.strip())
    else:
        excluded_terms = tuple(str(x).strip().lower() for x in (sig_exclude or ()) if str(x).strip())

    # Pre-collect per-column base sizes and StdDev/StdErr indices for statistical sig tests
    col_bases = [None] * len(vis_cols)
    if sig_test and sig_type in ("z_prev", "z_dual", "z_total", "t_prev"):
        base_priority = ("UnweightedBase", "Base", "EffectiveBase") if sig_type == "z_dual" else ("Base", "UnweightedBase", "EffectiveBase")
        best_rank = len(base_priority) + 1
        b_idx = 0
        for ax in side_axes:
            for e in ax["elements"]:
                b_idx += 1
                kr = row_keys[b_idx - 1]
                if kr is None:
                    continue
                et = e.get("type", "")
                rank = base_priority.index(et) if et in base_priority else (
                    0 if "base" in (e.get("label") or "").lower() else best_rank + 1
                )
                if rank < best_rank:
                    cand = []
                    for dj, _, _ in vis_cols:
                        bv = layer.get((kr, dj))
                        bnum = convert_value(bv[0], True)[0] if (bv and bv[0]) else None
                        cand.append(float(bnum) if isinstance(bnum, (int, float)) and bnum > 0 else None)
                    if any(x is not None for x in cand):
                        col_bases = cand
                        best_rank = rank
                        if best_rank == 0:
                            break
            if best_rank == 0:
                break

    sd_item_idx = next((idx_i for idx_i, it in enumerate(item_types) if "stddev" in it.lower()), None)
    se_item_idx = next((idx_i for idx_i, it in enumerate(item_types) if "stderr" in it.lower()), None)
    has_pct_item = any("percent" in item_types[i].lower() for i in active_indices if i < len(item_types))

    fmt_cache = {}
    for ax in side_axes:
        if not ax["elements"]:
            continue
        axis_label = (ax["label"] or ax["mdm"] or ax["name"] or "").strip()
        axis_label = re.sub(r"\.(Coding|Categories)$", "", axis_label)
        a_start = r
        ax_elems = ax["elements"]
        ax_base_idx = idx
        for e_pos, e in enumerate(ax_elems):
            idx += 1
            key_r = row_keys[idx - 1]
            is_base = e["type"] == "Base"
            is_any_base = e["type"] in ("Base", "UnweightedBase", "EffectiveBase") or "base" in (e.get("label") or "").lower()
            is_stat = e["type"] in STAT_TYPES
            if base_size is None and is_base and key_r is not None:
                v0 = layer.get((key_r, first_col_key))
                if v0 and v0[0] and NUM_RE.match(v0[0].strip()):
                    base_size = convert_value(v0[0])[0]
            if key_r is None or (hide and e["hidden_side"]):
                n_hidden_rows += 1
                continue
            lbl_low = (e["label"] or "").lower()
            row_sig_excluded = bool(sig_test and excluded_terms and any(term in lbl_low for term in excluded_terms))
            s_bold, s_italic, s_color, s_bg = element_style(e)
            if not s_bold and e["label"]:
                lbl_l = e["label"].lower()
                if any(tag in lbl_l for tag in NET_BOLD_TAGS):
                    s_bold = True
            bg = s_bg or (T["light"] if is_base else WHITE)
            border = "mtd_top" if r == a_start else "mtd"
            fcolor = _contrast_text(bg, s_color)
            sp = list(e.get("side_path") or [e["label"]])
            if side_cols > 1:
                if len(sp) > side_cols:
                    sp = sp[:side_cols - 1] + [" | ".join(x for x in sp[side_cols - 1:] if x)]
                elif len(sp) < side_cols:
                    sp = sp + [""] * (side_cols - len(sp))
                for sc_i, sc_txt in enumerate(sp):
                    merge(ws, r, 2 + sc_i, r + n_items - 1, 2 + sc_i, sc_txt,
                          tfm(6, bold=is_base or s_bold, italic=s_italic, color=fcolor, bg=bg,
                              border=border, align="left", valign="vcenter", wrap=True, nf="@",
                              indent=min(e["depth"], 15) if sc_i == side_cols - 1 else 0))
            else:
                if side_mode == "indent" and len(sp) > 1:
                    disp_lbl = sp[-1] or e["label"]
                    disp_indent = min(e["depth"] + len(sp) - 1, 15)
                else:
                    disp_lbl = e["label"]
                    disp_indent = min(e["depth"], 15)
                merge(ws, r, 2, r + n_items - 1, 2, disp_lbl,
                      tfm(6, bold=is_base or s_bold, italic=s_italic, color=fcolor, bg=bg,
                          border=border, align="left", valign="vcenter", wrap=True, nf="@",
                          indent=disp_indent))
            row_cells = [layer.get((key_r, dj)) for dj, _, _ in vis_cols]
            is_mean_elem = (e.get("type") == "Mean") or ("mean" in lbl_low)
            sib_sd_kr = None
            sib_se_kr = None
            if sig_test and is_mean_elem and sd_item_idx is None and se_item_idx is None:
                for sib_pos in range(e_pos + 1, min(len(ax_elems), e_pos + 6)):
                    sib = ax_elems[sib_pos]
                    sib_t = sib.get("type", "")
                    sib_l = (sib.get("label") or "").lower()
                    if sib_t == "Mean" or (sib_t not in STAT_TYPES and not any(w in sib_l for w in ("deviation", "error", "stddev", "stderr", "median", "min", "max"))):
                        break
                    sib_kr = row_keys[ax_base_idx + sib_pos]
                    if sib_kr is None:
                        continue
                    if sib_sd_kr is None and (sib_t in ("StdDev", "StandardDeviation") or "standard deviation" in sib_l or "stddev" in sib_l or "std dev" in sib_l):
                        sib_sd_kr = sib_kr
                    elif sib_se_kr is None and (sib_t in ("StdErr", "StandardError") or "standard error" in sib_l or "stderr" in sib_l or "std err" in sib_l):
                        sib_se_kr = sib_kr
            for row_pos, k in enumerate(active_indices):
                rr = r + row_pos
                srow(rr, th(15.75))
                itype_low = item_types[k].lower() if k < len(item_types) else ""
                is_pct_row = "percent" in itype_low
                is_count_row = has_pct_item and (("count" in itype_low) or (not is_pct_row and not is_stat and not is_mean_elem))
                is_mean_row = is_mean_elem or ("mean" in itype_low)
                prev_v = None
                prev_nfmt = None
                prev_raw = None
                prev_cj = None
                prev_grp = None
                tot_v = None
                tot_raw = None
                tot_cj = None
                if sig_test and sig_type == "z_total" and row_cells:
                    t_vals = row_cells[0]
                    if t_vals is not None and k < len(t_vals):
                        t_raw = t_vals[k]
                    elif row_pos == 0 and (is_any_base or is_stat) and t_vals is not None and len(t_vals) > 0:
                        t_raw = t_vals[0]
                    else:
                        t_raw = None
                    tv, tnfmt = convert_value(t_raw, convert_numbers, strip_pct)
                    if isinstance(tv, (int, float)):
                        tot_v = (tv, tnfmt)
                        tot_raw = t_raw
                        tot_cj = 0
                row_border = border if row_pos == 0 else "mtd"
                rr0 = rr - 1
                for cj, vals in enumerate(row_cells):
                    cur_grp = col_groups[cj]
                    if cur_grp != prev_grp:
                        prev_v = None
                        prev_nfmt = None
                        prev_raw = None
                        prev_cj = None
                        prev_grp = cur_grp
                    if vals is not None and k < len(vals):
                        raw = vals[k]
                    elif row_pos == 0 and (is_any_base or is_stat) and vals is not None and len(vals) > 0:
                        raw = vals[0]
                    else:
                        raw = None
                    v, nfmt = convert_value(raw, convert_numbers, strip_pct)
                    sig_dir = 0
                    col_inc = col_sig_included[cj]
                    if sig_test and col_inc and sig_type == "z_dual" and col_bases[cj] is not None and col_bases[cj] < 30:
                        sig_dir = 99
                    elif sig_test and col_inc and not is_base and not row_sig_excluded and isinstance(v, (int, float)):
                        if sig_type == "diff":
                            if isinstance(prev_v, (int, float)):
                                diff = v - prev_v
                                eff_thresh = (threshold_val / 100.0) if (convert_numbers and nfmt and nfmt.endswith("%")) else threshold_val
                                if abs(diff) >= eff_thresh:
                                    sig_dir = 1 if diff > 0 else -1
                        elif is_mean_row and sig_type in ("z_dual", "z_prev", "t_prev"):
                            if isinstance(prev_v, (int, float)) and prev_cj is not None:
                                n1, n2 = col_bases[prev_cj], col_bases[cj]
                                if sig_type != "z_dual" or (n1 and n2 and n1 >= 30 and n2 >= 30):
                                    se_sq = None
                                    if sd_item_idx is not None and n1 and n2 and row_cells[prev_cj] and vals:
                                        sd1 = convert_value(row_cells[prev_cj][sd_item_idx], True)[0]
                                        sd2 = convert_value(vals[sd_item_idx], True)[0]
                                        if isinstance(sd1, (int, float)) and isinstance(sd2, (int, float)):
                                            se_sq = (sd1 * sd1) / n1 + (sd2 * sd2) / n2
                                    elif sib_sd_kr is not None and n1 and n2:
                                        sd1_t = layer.get((sib_sd_kr, vis_cols[prev_cj][0]))
                                        sd2_t = layer.get((sib_sd_kr, vis_cols[cj][0]))
                                        sd1_r = sd1_t[k] if (sd1_t and k < len(sd1_t)) else (sd1_t[0] if sd1_t else None)
                                        sd2_r = sd2_t[k] if (sd2_t and k < len(sd2_t)) else (sd2_t[0] if sd2_t else None)
                                        sd1 = convert_value(sd1_r, True)[0]
                                        sd2 = convert_value(sd2_r, True)[0]
                                        if isinstance(sd1, (int, float)) and isinstance(sd2, (int, float)):
                                            se_sq = (sd1 * sd1) / n1 + (sd2 * sd2) / n2
                                    if se_sq is None:
                                        if se_item_idx is not None and row_cells[prev_cj] and vals:
                                            se1 = convert_value(row_cells[prev_cj][se_item_idx], True)[0]
                                            se2 = convert_value(vals[se_item_idx], True)[0]
                                            if isinstance(se1, (int, float)) and isinstance(se2, (int, float)):
                                                se_sq = se1 * se1 + se2 * se2
                                        elif sib_se_kr is not None:
                                            se1_t = layer.get((sib_se_kr, vis_cols[prev_cj][0]))
                                            se2_t = layer.get((sib_se_kr, vis_cols[cj][0]))
                                            se1_r = se1_t[k] if (se1_t and k < len(se1_t)) else (se1_t[0] if se1_t else None)
                                            se2_r = se2_t[k] if (se2_t and k < len(se2_t)) else (se2_t[0] if se2_t else None)
                                            se1 = convert_value(se1_r, True)[0]
                                            se2 = convert_value(se2_r, True)[0]
                                            if isinstance(se1, (int, float)) and isinstance(se2, (int, float)):
                                                se_sq = se1 * se1 + se2 * se2
                                    if se_sq and se_sq > 0:
                                        t_stat = (v - prev_v) / math.sqrt(se_sq)
                                        if sig_type == "z_dual":
                                            if abs(t_stat) >= Z_CRIT["95%"]:
                                                sig_dir = 2 if t_stat > 0 else -2
                                            elif abs(t_stat) >= Z_CRIT["90%"]:
                                                sig_dir = 1 if t_stat > 0 else -1
                                        elif abs(t_stat) >= z_crit:
                                            sig_dir = 1 if t_stat > 0 else -1
                        elif sig_type in ("z_prev", "z_dual", "z_total") and not is_stat and not is_count_row:
                            if sig_type == "z_dual" and col_bases[cj] is not None and col_bases[cj] < 30:
                                sig_dir = 99
                            ref_pair = (prev_v, prev_nfmt, prev_raw, prev_cj) if sig_type in ("z_prev", "z_dual") else (
                                (tot_v[0], tot_v[1], tot_raw, tot_cj) if (tot_v is not None and cj != tot_cj) else None
                            )
                            if sig_dir != 99 and ref_pair is not None and isinstance(ref_pair[0], (int, float)):
                                ref_val, ref_nfmt, ref_raw, ref_cj = ref_pair
                                n1 = col_bases[ref_cj] if ref_cj is not None else None
                                n2 = col_bases[cj]
                                if n1 and n2 and n1 > 0 and n2 > 0 and (sig_type != "z_dual" or (n1 >= 30 and n2 >= 30)):
                                    def _to_prop(val, nf, raw_s, n_base):
                                        if nf and nf.endswith("%"):
                                            p_val = float(val)
                                        elif is_pct_row or (strip_pct and isinstance(raw_s, str) and raw_s.rstrip().endswith("%")):
                                            p_val = float(val) / 100.0
                                        elif 0 <= val <= n_base:
                                            p_val = float(val) / n_base
                                        else:
                                            return None
                                        return p_val if 0.0 <= p_val <= 1.0 else None
                                    p1 = _to_prop(ref_val, ref_nfmt, ref_raw, n1)
                                    p2 = _to_prop(v, nfmt, raw, n2)
                                    if p1 is not None and p2 is not None:
                                        if sig_type == "z_total" and n1 > n2:
                                            n_rest = n1 - n2
                                            p_rest = (p1 * n1 - p2 * n2) / n_rest
                                            p_rest = max(0.0, min(1.0, p_rest))
                                            p_pool = (p2 * n2 + p_rest * n_rest) / (n2 + n_rest)
                                            se = math.sqrt(max(0.0, p_pool * (1.0 - p_pool) * (1.0 / n2 + 1.0 / n_rest)))
                                            z = (p2 - p_rest) / se if se > 0 else 0.0
                                        else:
                                            p_pool = (p1 * n1 + p2 * n2) / (n1 + n2)
                                            se = math.sqrt(max(0.0, p_pool * (1.0 - p_pool) * (1.0 / n1 + 1.0 / n2)))
                                            z = (p2 - p1) / se if se > 0 else 0.0
                                        if sig_type == "z_dual":
                                            if abs(z) >= Z_CRIT["95%"]:
                                                sig_dir = 2 if z > 0 else -2
                                            elif abs(z) >= Z_CRIT["90%"]:
                                                sig_dir = 1 if z > 0 else -1
                                        elif abs(z) >= z_crit:
                                            sig_dir = 1 if z > 0 else -1
                    c_bold = True if sig_dir in (1, -1, 2, -2) else (is_base or s_bold or cj == 0)
                    fkey = (c_bold, sig_dir, nfmt, bg, fcolor, s_italic, row_border)
                    final_fmt = fmt_cache.get(fkey)
                    if final_fmt is None:
                        if sig_dir == 2 or (sig_dir == 1 and sig_type != "z_dual"):
                            c_bg = sig_inc_color
                            c_col = _contrast_text(c_bg)
                        elif sig_dir == -2 or (sig_dir == -1 and sig_type != "z_dual"):
                            c_bg = sig_dec_color
                            c_col = _contrast_text(c_bg)
                        elif sig_dir == 1 and sig_type == "z_dual":
                            c_bg = _tint_hex(sig_inc_color, 0.78)
                            c_col = _contrast_text(c_bg)
                        elif sig_dir == -1 and sig_type == "z_dual":
                            c_bg = _tint_hex(sig_dec_color, 0.78)
                            c_col = _contrast_text(c_bg)
                        elif sig_dir == 99:
                            c_bg = "#D9D9D9"
                            c_col = fcolor
                        else:
                            c_col, c_bg = fcolor, bg
                        final_fmt = fmt_cache[fkey] = tfm(
                            6, bold=c_bold, italic=s_italic, color=c_col, bg=c_bg,
                            border=row_border, align="center", valign="vcenter", nf=nfmt)
                    if isinstance(v, (int, float)):
                        ws.write_number(rr0, (data_col0 - 1) + cj, v, final_fmt)
                    elif v is None or v == "":
                        ws.write_blank(rr0, (data_col0 - 1) + cj, None, final_fmt)
                    else:
                        put(ws, rr, data_col0 + cj, v, final_fmt)
                    if col_inc:
                        if isinstance(v, (int, float)):
                            prev_v = v
                            prev_nfmt = nfmt
                            prev_raw = raw
                            prev_cj = cj
                        else:
                            prev_v = None
                            prev_nfmt = None
                            prev_raw = None
                            prev_cj = None

                if is_base and row_pos >= 1:
                    merge(ws, rr, data_col0, rr, last_col, None,
                          tfm(6, bold=True, color=fcolor, bg=bg, border="mtd",
                              align="center", nf="0%"))
            r += n_items
        if r > a_start:
            merge(ws, a_start, 1, r - 1, 1, axis_label,
                  tfm(7, bold=True, bg=WHITE, border="mtd_top", align="center",
                      valign="vcenter", wrap=True, rotation=90))
    if n_hidden_rows or n_hidden_cols:
        log(f"  {name}: removed {n_hidden_rows} hidden row(s) and {n_hidden_cols} hidden column(s)")

    f_blank = tfm(6, bold=True, bg=WHITE, border="mtd", align="center", nf="0")
    merge(ws, r, 1, r + 1, 1, None, f_blank)
    for sc_i in range(side_cols):
        merge(ws, r, 2 + sc_i, r + 1, 2 + sc_i, None, f_blank)
    for k in range(2):
        srow(r + k, th(12.75))
        merge(ws, r + k, data_col0, r + k, last_col, None, f_blank)
    body_end = r + 1
    put(ws, body_end + 2, 1, info.get("prepared_for", "Prepared for "), tfm())
    srow(body_end + 1, th(12.75))
    srow(body_end + 2, th(15.75))
    if base_size is None:
        try:
            base_size = int(float(info.get("table_base") or 0)) or None
        except ValueError:
            base_size = None

    info["freeze_rows"] = 5 + levels

    return body_end + 6, base_size


def build_main_sheets(wb, mtd_path, tables, infos, wave, convert_numbers, log, progress,
                      layout="single", renumber=True, group_rows=True, collapse_groups=False,
                      map_mode="auto", sig_test=False, sig_threshold="Any",
                      sig_inc_color="#2E7D32", sig_dec_color="#C62828",
                      sig_exclude="Unweighted Base, Weighted Base, Effective Base",
                      sig_include_cols="",
                      sig_type="diff",
                      side_mode="join", strip_pct=True, cell_filter="all", cancel_event=None):
    T = THEME
    used = {"toc", "all_tables"}
    multi = layout == "multi"
    toc = wb.add_worksheet("ToC")
    ws = None if multi else wb.add_worksheet("All_Tables")

    try:
        user = getpass.getuser()
    except Exception:
        user = os.environ.get("USERNAME", "")
    project = os.path.splitext(os.path.basename(mtd_path))[0]
    f16, f12 = fm(size=16, bold=True, align="left"), fm(size=12, align="left")
    for i, (k, v) in enumerate([("Project:", project),
                                ("Wave:", wave), ("Generated by:", user)], start=1):
        put(toc, i, 1, k, f16)
        put(toc, i, 2, v, f12)
    put(toc, 5, 1, "Date:", f16)
    put(toc, 5, 2, datetime.now(), fm(size=12, align="left", nf=r"dd\.mm\.yyyy\ hh:mm"))
    f_hdr = fm(size=12, bold=True, color=T["on_accent"], bg=T["accent"], align="left")
    for c, h in enumerate(["Table name", "Table title", "Base", "Base Size"], start=1):
        put(toc, 7, c, h, f_hdr)
    for col, w in ((0, 20.7), (1, 100.7), (2, 40.7), (3, 20.7)):
        toc.set_column(col, col, w)

    if sig_test:
        sig_type_label = next((k for k, v in SIG_TYPES.items() if v == sig_type), sig_type)
        put(toc, 1, 3, f"Sig Test Legend ({sig_type_label})", fm(size=12, bold=True, align="left"))
        lvl_lbl = "Confidence" if sig_type != "diff" else "Threshold"
        put(toc, 2, 3, f"{lvl_lbl}: {sig_threshold}", fm(size=11, align="left"))
        if sig_type == "z_dual":
            inc90 = _tint_hex(sig_inc_color, 0.78)
            dec90 = _tint_hex(sig_dec_color, 0.78)
            put(toc, 3, 3, "Higher 95%", fm(size=11, bold=True, color=_contrast_text(sig_inc_color),
                                            bg=sig_inc_color, border="mtd", align="center"))
            put(toc, 3, 4, "Lower 95%", fm(size=11, bold=True, color=_contrast_text(sig_dec_color),
                                           bg=sig_dec_color, border="mtd", align="center"))
            put(toc, 4, 3, "Higher 90%", fm(size=11, bold=True, color=_contrast_text(inc90),
                                            bg=inc90, border="mtd", align="center"))
            put(toc, 4, 4, "Lower 90%", fm(size=11, bold=True, color=_contrast_text(dec90),
                                           bg=dec90, border="mtd", align="center"))
            put(toc, 5, 3, "Below Min Base (n<30)", fm(size=10, color=BLACK, bg="#D9D9D9", border="mtd", align="center"))
            if sig_exclude:
                put(toc, 6, 3, f"Excluded rows: {sig_exclude}", fm(size=10, italic=True, align="left"))
        else:
            put(toc, 3, 3, "Increase (+)", fm(size=11, bold=True, color=_contrast_text(sig_inc_color),
                                              bg=sig_inc_color, border="mtd", align="center"))
            put(toc, 3, 4, "Decrease (-)", fm(size=11, bold=True, color=_contrast_text(sig_dec_color),
                                              bg=sig_dec_color, border="mtd", align="center"))
            if sig_exclude:
                put(toc, 4, 3, f"Excluded rows: {sig_exclude}", fm(size=10, italic=True, align="left"))
            if sig_include_cols:
                put(toc, 5, 3, f"Included cols: {sig_include_cols}", fm(size=10, italic=True, align="left"))

    def set_widths(sheet, s_cols=1):
        sheet.set_column(0, 0, 6)
        if s_cols > 1:
            sheet.set_column(1, s_cols, 24)
            sheet.set_column(1 + s_cols, 200 + s_cols, TABLE_COL_WIDTH)
        else:
            sheet.set_column(1, 1, 50)
            sheet.set_column(2, 200, TABLE_COL_WIDTH)

    if ws is not None:
        set_widths(ws)
        ws.outline_settings(True, False, True, False)
        ws.freeze_panes(0, 2)

    f11 = fm(size=11, align="left")
    f11_link = fm(size=11, color=T["accent"], align="left")
    r0 = 1
    total = len(tables) if hasattr(tables, "__len__") else None
    count = 0
    max_side_cols = 1
    for i, t in enumerate(tables):
        if cancel_event is not None and cancel_event.is_set():
            raise ConversionCancelled("Conversion cancelled by user.")
        count += 1
        mtd_name = t.get("Name", f"T{i + 1}")
        info = infos[i] if infos is not None else build_table_info(t)
        info["table_base"] = t.get("Base")
        toc_row = 8 + i
        display_name = f"T{i + 1}" if renumber else mtd_name
        if multi:
            link_sheet = safe_sheet_name(display_name, used)
            display_name = link_sheet
            ws = wb.add_worksheet(link_sheet)
            set_widths(ws)
            r0 = 1
        else:
            link_sheet = "All_Tables"
        this_r0 = r0
        r0, base_size = write_block(ws, r0, mtd_name, info, toc_row, convert_numbers, log,
                                    omit_hidden_cols=True,
                                    group=group_rows and not multi,
                                    collapsed=collapse_groups and not multi,
                                    map_mode=map_mode,
                                    sig_test=sig_test,
                                    sig_threshold=sig_threshold,
                                    sig_inc_color=sig_inc_color,
                                    sig_dec_color=sig_dec_color,
                                    sig_exclude=sig_exclude,
                                    sig_include_cols=sig_include_cols,
                                    sig_type=sig_type,
                                    side_mode=side_mode,
                                    strip_pct=strip_pct,
                                    cell_filter=cell_filter)
        sc = info.get("side_cols", 1)
        if sc > max_side_cols:
            max_side_cols = sc
        if infos is None:
            t.clear()
        if multi:
            if sc > 1:
                set_widths(ws, sc)
            ws.freeze_panes(info["freeze_rows"], 1 + sc)
        elif r0 - 1 > EXCEL_MAX_ROWS:
            total_str = f" of {total}" if total is not None else ""
            raise ValueError(
                f"The single 'All_Tables' sheet would pass Excel's {EXCEL_MAX_ROWS:,}-row limit "
                f"at table {mtd_name} (table {i + 1}{total_str}). Use the Multi sheet "
                "layout, or select fewer tables with 'Select Tables...'.")
        put(toc, toc_row, 1, display_name, f11)
        link(toc, toc_row, 2, link_sheet, f"A{this_r0}", info["title"], f11_link)
        put(toc, toc_row, 3, info["base_text"], f11)
        put(toc, toc_row, 4, base_size, f11)
        if progress and total and (i % 10 == 0 or i == total - 1):
            progress(10 + int(75 * (i + 1) / total))
        if i and i % 100 == 0:
            log(f"  {i}" + (f" / {total}" if total else "") + " tables written")

    if not multi and max_side_cols > 1 and ws is not None:
        set_widths(ws, max_side_cols)
        ws.freeze_panes(0, 1 + max_side_cols)
    last = 7 + count
    toc.autofilter(6, 0, max(7, last - 1), 3)
    toc.freeze_panes(7, 0)
    merge(toc, last + 2, 1, last + 2, 4, f"\u00a9 {APP_BRAND} | Created by {APP_AUTHOR}", f11)
    return used


# --------------------------------------------------------------------------
# Table listing (for the table picker) and filtering
# --------------------------------------------------------------------------
def list_tables(mtd_path):
    try:
        out = _list_tables_fast(mtd_path)
        if out:
            return out
    except Exception:
        pass
    return _list_tables_slow(mtd_path)


class _AttrBag:
    def __init__(self, attrs):
        self.attrs = attrs

    def get(self, key, default=None):
        return self.attrs.get(key, default)


_ATTR_RE = re.compile(rb'([A-Za-z_][\w:.\-]*)\s*=\s*"([^"]*)"')
_TAG_BODY = rb'(?=[\s>/])((?:"[^"]*"|\'[^\']*\'|[^>"\'])*)>'
_TABLE_TAG_RE = re.compile(rb"<Table" + _TAG_BODY)
_ANNOT_TAG_RE = re.compile(rb"<Annotation" + _TAG_BODY)


def _bytes_attrs(raw):
    import html
    return {k.decode("utf-8", "replace"): html.unescape(v.decode("utf-8", "replace"))
            for k, v in _ATTR_RE.findall(raw)}


_IO_BUF_SIZE = 8 * 1024 * 1024


def _is_network_path(path):
    p = os.path.abspath(str(path))
    if p.startswith("\\\\"):
        return True
    if sys.platform.startswith("win"):
        try:
            import ctypes
            drive = os.path.splitdrive(p)[0]
            if drive:
                return ctypes.windll.kernel32.GetDriveTypeW(drive + "\\") == 4
        except Exception:
            pass
    return False


def _iter_table_blocks_buffered(path, chunk_size=_IO_BUF_SIZE):
    """Yield (raw_table_bytes, tag_end_offset, attrs) sequentially using large buffered reads."""
    buf = b""
    eof = False
    with open(path, "rb", buffering=chunk_size) as f:
        while True:
            pos = buf.find(b"<Table")
            while pos == -1:
                if eof:
                    return
                tail = buf[-16:] if len(buf) >= 16 else buf
                chunk = f.read(chunk_size)
                if not chunk:
                    eof = True
                    buf = tail
                else:
                    buf = tail + chunk
                pos = buf.find(b"<Table")
            if pos > 0:
                buf = buf[pos:]
            while len(buf) < 32768 and not eof:
                chunk = f.read(chunk_size)
                if not chunk:
                    eof = True
                    break
                buf += chunk
            m = _TABLE_TAG_RE.match(buf[:32768])
            if not m:
                buf = buf[6:]
                continue
            attrs = _bytes_attrs(m.group(1))
            body = m.end()
            if m.group(1).rstrip().endswith(b"/"):
                end = body
            else:
                end_tag = buf.find(b"</Table>", body)
                while end_tag == -1 and not eof:
                    chunk = f.read(chunk_size)
                    if not chunk:
                        eof = True
                        break
                    search_from = max(body, len(buf) - 16)
                    buf += chunk
                    end_tag = buf.find(b"</Table>", search_from)
                end = len(buf) if end_tag == -1 else end_tag + 8
            yield buf[:end], body, attrs
            buf = buf[max(end, body):]


def _parse_table_summary(block, body, end, attrs):
    has_data = False
    cv_pos = block.find(b"<CellValues", body, end)
    search_start = cv_pos if cv_pos != -1 else body
    rp = block.find(b"<row", search_start, end)
    if rp == -1 and search_start != body:
        rp = block.find(b"<row", body, end)
    tries = 0
    while rp != -1 and tries < 200:
        end_tag_pos = block.find(b">", rp, end)
        if end_tag_pos != -1:
            head = block[rp:end_tag_pos + 1]
            if re.match(rb"<row[\s/>]", head):
                for m_attr in re.finditer(rb'\sc(\d+)\s*=\s*(["\'])(.*?)\2', head):
                    if m_attr.group(3).strip():
                        has_data = True
                        break
                if has_data:
                    break
                if not head.rstrip(b"/>").endswith(b"/"):
                    close_p = block.find(b"</row>", end_tag_pos + 1, end)
                    if close_p != -1 and block[end_tag_pos + 1:close_p].strip():
                        has_data = True
                        break
        rp = block.find(b"<row", rp + 4, end)
        tries += 1
    annots = []
    ap = block.find(b'Position="LeftHeader"', body, end)
    if ap != -1:
        a0 = block.rfind(b"<Annotation", body, ap)
        am = _ANNOT_TAG_RE.match(block[a0:a0 + 100000]) if a0 != -1 else None
        if am:
            a = _bytes_attrs(am.group(1))
            annots = [("LeftHeader", a.get("Specification", ""), a.get("Text", ""))]
    title, base = title_and_base(_AttrBag(attrs), annots)
    return {"name": attrs["Name"], "title": title, "base": base, "has_data": has_data}


def _list_tables_fast(path):
    if _is_network_path(path):
        out = []
        for block, body, attrs in _iter_table_blocks_buffered(path):
            if attrs.get("Name") is not None:
                out.append(_parse_table_summary(block, body, len(block), attrs))
        return out
    import mmap
    out = []
    with open(path, "rb") as f:
        if os.fstat(f.fileno()).st_size == 0:
            return out
        with mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ) as mm:
            size = len(mm)
            pos = mm.find(b"<Table")
            while pos != -1:
                m = _TABLE_TAG_RE.match(mm[pos:pos + 32768])
                if not m:
                    pos = mm.find(b"<Table", pos + 6)
                    continue
                attrs = _bytes_attrs(m.group(1))
                body = pos + m.end()
                if m.group(1).rstrip().endswith(b"/"):
                    end = body
                else:
                    end = mm.find(b"</Table>", body)
                    end = size if end == -1 else end
                if attrs.get("Name") is not None:
                    out.append(_parse_table_summary(mm, body, end, attrs))
                pos = mm.find(b"<Table", max(end, body))
    return out


def _list_tables_slow(mtd_path):
    out = []
    with open(mtd_path, "rb", buffering=_IO_BUF_SIZE) as f:
        for _ev, el in ET.iterparse(f, events=("end",)):
            if el.tag == "Table" and el.get("Name") is not None:
                title, base = title_and_base(el, parse_annotations(el.find("Annotations")))
                out.append({"name": el.get("Name"), "title": title, "base": base,
                            "has_data": table_has_data(el)})
                el.clear()
    return out


def filter_tables(tables, query):
    words = [w for w in (query or "").lower().split() if w]
    if not words:
        return list(tables)
    return [t for t in tables
            if all(w in (t.get("hay") or f"{t['name']} {t['title']} {t['base']}".lower())
                   for w in words)]


def parse_table_spec(spec):
    return {x.strip() for x in re.split(r"[;,]", spec or "") if x.strip()}


# --------------------------------------------------------------------------
# Optional spec sheets
# --------------------------------------------------------------------------
def spec_sheet(wb, used, name, headers, rows, mono_col=None, indent=None,
               widths=None, autofilter=True):
    ws = wb.add_worksheet(safe_sheet_name(name, used))
    f_hdr = fm(size=10, bold=True, color=WHITE, bg="#1F4E78", align="center",
               valign="vcenter", wrap=True, font="Calibri")
    f_body = fm(size=10, font="Calibri")
    f_mono = fm(size=9, font="Consolas")
    maxw = [len(str(h)) for h in headers]
    for c, h in enumerate(headers, start=1):
        put(ws, 1, c, h, f_hdr)
    for r, row in enumerate(rows, start=2):
        for c, v in enumerate(row, start=1):
            f = f_body
            if mono_col == c - 1:
                f = f_mono
            elif indent and indent[0] == c - 1 and indent[1][r - 2]:
                f = fm(size=10, font="Calibri", indent=min(indent[1][r - 2], 15))
            put(ws, r, c, v, f)
            if v is not None:
                longest = max((len(x) for x in str(v).split("\n")), default=0)
                if longest > maxw[c - 1]:
                    maxw[c - 1] = longest
    for c, w in enumerate(maxw):
        ws.set_column(c, c, (widths or {}).get(c, max(8, min(60, w + 2))))
    ws.freeze_panes(1, 0)
    if autofilter and rows:
        ws.autofilter(0, 0, len(rows), len(headers) - 1)


def build_extra_sheets(wb, root, tables, infos, used, include_routing):
    rows = []
    for i, t in enumerate(tables):
        info = infos[i]
        rows.append([t.get("Name"), t.get("Description"), t.get("Base"), t.get("Level"),
                     "Yes" if table_has_data(t) else "No", t.get("DatePopulated"),
                     "; ".join(f"{a['role']}: {a['name']}" for a in info["axes"]),
                     ", ".join(info["cell_items"]), describe_children(t.find("Filters")),
                     describe_children(t.find("Statistics"))])
    spec_sheet(wb, used, "Spec_Tables",
               ["Table", "Description", "Base (attr)", "Level", "Populated",
                "Date Populated", "Axes", "Cell Items", "Filters", "Statistics"], rows)

    rows, depths = [], []
    for i, t in enumerate(tables):
        for ax in infos[i]["axes"]:
            for seq, e in enumerate(ax["elements"], start=1):
                rows.append([t.get("Name"), ax["role"], ax["name"], seq, e["depth"],
                             e["label"], e["name"], e["type"], e["parent"], e["expression"]])
                depths.append(e["depth"])
    spec_sheet(wb, used, "Spec_Elements",
               ["Table", "Axis Role", "Axis Name", "Seq", "Depth", "Label",
                "Element Name", "Type", "Parent", "Net Expression"], rows, indent=(5, depths))

    rows = []
    default = root.find("Default")
    scopes = [("(Default)", parse_properties(default.find("Properties")) if default is not None else [])]
    scopes += [(t.get("Name"), infos[i]["properties"]) for i, t in enumerate(tables)]
    for scope, props in scopes:
        for n, ty, v in props:
            rows.append([scope, n, ty, v])
    spec_sheet(wb, used, "Spec_Properties", ["Scope", "Property", "Type Code", "Value"], rows)

    if include_routing and any(True for _ in root.iter("Routing")):
        rows = []
        for rt in root.iter("Routing"):
            for i, line in enumerate(rt.get("Script", "").replace("\r\n", "\n").split("\n"), 1):
                rows.append([rt.get("Name"), i, line])
        spec_sheet(wb, used, "Routing_Script", ["Routing Name", "Line", "Script"], rows,
                   mono_col=2, widths={0: 32, 1: 7, 2: 120}, autofilter=False)


def _extract_selected_tables_fast(mtd_path, wanted):
    """Scan <Table ...> blocks via 8MB buffered reader (network) or mmap (local), stopping early."""
    selected = []
    n_total = 0
    remaining = set(wanted)
    try:
        if _is_network_path(mtd_path):
            for block, _body, attrs in _iter_table_blocks_buffered(mtd_path):
                name = attrs.get("Name")
                if name is not None:
                    n_total += 1
                    if name in remaining:
                        selected.append(ET.fromstring(block))
                        remaining.discard(name)
                        if not remaining:
                            break
            return selected, n_total
        import mmap
        with open(mtd_path, "rb") as f:
            if os.fstat(f.fileno()).st_size == 0:
                return [], 0
            with mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ) as mm:
                size = len(mm)
                pos = mm.find(b"<Table")
                while pos != -1:
                    m = _TABLE_TAG_RE.match(mm[pos:pos + 32768])
                    if not m:
                        pos = mm.find(b"<Table", pos + 6)
                        continue
                    attrs = _bytes_attrs(m.group(1))
                    body = pos + m.end()
                    if m.group(1).rstrip().endswith(b"/"):
                        end = body
                    else:
                        end_tag = mm.find(b"</Table>", body)
                        end = size if end_tag == -1 else end_tag + 8
                    name = attrs.get("Name")
                    if name is not None:
                        n_total += 1
                        if name in remaining:
                            selected.append(ET.fromstring(mm[pos:end]))
                            remaining.discard(name)
                            if not remaining:
                                break
                    pos = mm.find(b"<Table", max(end, body))
        return selected, n_total
    except Exception:
        stats = {"total": 0, "written": 0}
        sel = list(_extract_all_tables_iter(mtd_path, True, wanted=wanted, stats=stats))
        return sel, stats["total"]


def _extract_all_tables_iter(mtd_path, include_unpopulated, wanted=None, stats=None):
    """Stream <Table> elements via 8MB-buffered iterparse, yielding/collecting only needed tables."""
    remaining = set(wanted) if wanted is not None else None
    with open(mtd_path, "rb", buffering=_IO_BUF_SIZE) as f:
        for _ev, el in ET.iterparse(f, events=("end",)):
            if el.tag == "Table":
                name = el.get("Name")
                if name is not None:
                    if stats is not None:
                        stats["total"] += 1
                    keep = (name in remaining) if remaining is not None else (include_unpopulated or table_has_data(el))
                    if keep:
                        if stats is not None:
                            stats["written"] += 1
                        yield el
                        if remaining is not None:
                            remaining.discard(name)
                            if not remaining:
                                break
                    else:
                        el.clear()
                else:
                    el.clear()
            elif el.tag not in ("Axes", "Axis", "SubAxes", "Elements", "Element", "SubElements",
                                "Style", "CellItems", "CellItem", "CellValues", "Layer", "row",
                                "Annotations", "Annotation", "Properties", "property", "Filters",
                                "Statistics", "Tables"):
                el.clear()


# --------------------------------------------------------------------------
# Main conversion
# --------------------------------------------------------------------------
def populate_mtd_via_tom(mtd_path, log=print):
    """Populate/recalculate tables in a TOM-generated .mtd via Windows COM before Excel export."""
    if not sys.platform.startswith("win"):
        log("  note: TOM table generation requires Windows COM (win32com/pythoncom).")
        return False
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        log("  note: pywin32 is not installed; skipping TOM table generation.")
        return False

    abs_mtd = os.path.abspath(mtd_path)
    base_no_ext = os.path.splitext(abs_mtd)[0]
    ddf_path = base_no_ext + ".ddf" if os.path.exists(base_no_ext + ".ddf") else None
    mdd_path = base_no_ext + ".mdd" if os.path.exists(base_no_ext + ".mdd") else None

    co_init = False
    try:
        pythoncom.CoInitialize()
        co_init = True
        try:
            from win32com.client import gencache
            doc = gencache.EnsureDispatch("TOM.Document")
        except Exception:
            doc = win32com.client.Dispatch("TOM.Document")
        doc.Open(abs_mtd)
        ds = getattr(doc, "DataSet", None)
        if ds is not None and ddf_path:
            try:
                if mdd_path:
                    ds.Load(mdd_path, "mrDataFileDsc", ddf_path)
                else:
                    ds.Load(ddf_path, "mrDataFileDsc", ddf_path)
            except Exception:
                pass
        for method_name in ("GenerateAllTables", "GenerateTables", "Populate", "Refresh", "Recalculate"):
            fn = getattr(doc, method_name, None)
            if callable(fn):
                try:
                    fn()
                    break
                except Exception:
                    continue
        try:
            doc.Save(abs_mtd)
        except Exception:
            doc.Save()
        log(f"  populated MTD tables via TOM: {os.path.basename(abs_mtd)}")
        return True
    except Exception as e:
        log(f"  warning: TOM table generation skipped ({e})")
        return False
    finally:
        if co_init:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def convert_mtd_to_excel(mtd_path, xlsx_path, wave="AdHoc", include_unpopulated=False,
                         extra_sheets=False, convert_numbers=True,
                         layout="single", theme="Kantar Gold", keep_mtd_names=False,
                         table_names=None, group_rows=True, collapse_groups=False,
                         map_mode="auto", sig_test=False, sig_threshold="Any",
                         sig_inc_color="#2E7D32", sig_dec_color="#C62828",
                         sig_exclude="Unweighted Base, Weighted Base, Effective Base",
                         sig_include_cols="",
                         sig_type="diff",
                         side_mode="join", strip_pct=True, cell_filter="all",
                         generate_tom_tables=False, cancel_event=None,
                         log=print, progress=None):
    global _WB, _FMT
    if xlsxwriter is None:
        raise RuntimeError("The 'xlsxwriter' package is required.\n"
                           "Install it with:  pip install xlsxwriter")
    t_start = time.time()
    apply_theme(theme)
    if generate_tom_tables:
        populate_mtd_via_tom(mtd_path, log=log)
    log(f"Reading {mtd_path}")
    root = None
    infos = None
    stream_stats = None
    if not extra_sheets and table_names is not None:
        wanted = set(table_names)
        tables, n_total = _extract_selected_tables_fast(mtd_path, wanted)
        missing = wanted - {t.get("Name") for t in tables}
        log(f"Found {n_total} table(s); {len(tables)} selected")
        if missing:
            log(f"  WARNING: {len(missing)} selected table(s) not found: "
                + ", ".join(sorted(missing)[:10]) + (" ..." if len(missing) > 10 else ""))
        if not tables:
            raise ValueError("No tables to export â€” this MTD may contain unpopulated/layout-only tables (try ticking 'Include unpopulated tables'), or no matching tables were selected.")
    elif not extra_sheets:
        stream_stats = {"total": 0, "written": 0}
        tables = _extract_all_tables_iter(mtd_path, include_unpopulated, stats=stream_stats)
    else:
        root = ET.parse(mtd_path).getroot()
        if root.tag != "Document":
            log(f"WARNING: root element is <{root.tag}>, expected <Document>. Trying anyway.")
        tables_node = root.find("Tables")
        all_tables = list(tables_node.findall("Table")) if tables_node is not None else []
        if table_names is not None:
            wanted = set(table_names)
            tables = [t for t in all_tables if t.get("Name") in wanted]
            missing = wanted - {t.get("Name") for t in tables}
            log(f"Found {len(all_tables)} table(s); {len(tables)} selected")
            if missing:
                log(f"  WARNING: {len(missing)} selected table(s) not found: "
                    + ", ".join(sorted(missing)[:10]) + (" ..." if len(missing) > 10 else ""))
        else:
            tables = all_tables if include_unpopulated else [t for t in all_tables if table_has_data(t)]
            skipped = len(all_tables) - len(tables)
            log(f"Found {len(all_tables)} table(s); writing {len(tables)}"
                + (f" ({skipped} empty/unpopulated skipped)" if skipped else ""))
        if not tables:
            raise ValueError("No tables to export â€” this MTD may contain unpopulated/layout-only tables (try ticking 'Include unpopulated tables'), or no matching tables were selected.")
        infos = [build_table_info(t) for t in tables]

    if progress:
        progress(5)
    _FMT = {}
    tmp_fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx")
    os.close(tmp_fd)
    _WB = xlsxwriter.Workbook(tmp_xlsx, {
        "strings_to_numbers": False, "strings_to_formulas": False,
        "strings_to_urls": False, "nan_inf_to_errors": True})
    _WB.use_zip64()
    closed = False
    try:
        used = build_main_sheets(_WB, mtd_path, tables, infos, wave, convert_numbers,
                                 log, progress, layout=layout, renumber=not keep_mtd_names,
                                 group_rows=group_rows, collapse_groups=collapse_groups,
                                 map_mode=map_mode, sig_test=sig_test, sig_threshold=sig_threshold,
                                 sig_inc_color=sig_inc_color, sig_dec_color=sig_dec_color,
                                 sig_exclude=sig_exclude, sig_include_cols=sig_include_cols,
                                 sig_type=sig_type, side_mode=side_mode,
                                 strip_pct=strip_pct, cell_filter=cell_filter, cancel_event=cancel_event)
        if stream_stats is not None:
            if stream_stats["written"] == 0:
                raise ValueError("No tables to export (nothing selected, or no populated tables in this "
                                 "MTD - tick 'Include unpopulated tables' to export the layout only).")
            skipped = stream_stats["total"] - stream_stats["written"]
            log(f"Found {stream_stats['total']} table(s); writing {stream_stats['written']}"
                + (f" ({skipped} empty/unpopulated skipped)" if skipped else ""))
        if extra_sheets:
            log("Building extra spec sheets")
            build_extra_sheets(_WB, root, tables, infos, used, True)
        log(f"Saving {xlsx_path}")
        _WB.close()
        closed = True
        _WB = None
        shutil.move(tmp_xlsx, xlsx_path)
    finally:
        if not closed and _WB is not None:
            try:
                _WB.close()
            except Exception:
                pass
            _WB = None
        if os.path.exists(tmp_xlsx):
            try:
                os.remove(tmp_xlsx)
            except Exception:
                pass
    if progress:
        progress(100)
    log(f"Done in {time.time() - t_start:.1f} s.")
    return xlsx_path


# --------------------------------------------------------------------------
# GUI  (MTD to Excel - Kantar brand design, tabbed right panel)
# --------------------------------------------------------------------------
APP_ICON = "MTD_to_Excel.ico"


def resource_path(name):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, colorchooser

    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Kantar.MTDtoExcel")
        except Exception:
            pass

    B_BLUE    = "#2484FF"; B_BLUE_80 = "#4F9BFE"; B_BLUE_60 = "#77B1FB"
    B_BLUE_40 = "#A1C8F9"; B_BLUE_20 = "#CBDEF7"
    B_LILAC   = "#A973F9"; B_LILAC_20 = "#E6DBF6"
    B_ORANGE  = "#FF852D"
    B_BLACK   = "#1E1E1E"; B_GREY = "#747474"; B_LINE = "#CACACA"
    BG        = "#FFFFFF"
    GUI_NAME  = "MTD to Excel"

    root = tk.Tk()
    root.title(f"{GUI_NAME}  |  {APP_BRAND}")
    try:
        root.iconbitmap(resource_path(APP_ICON))
    except Exception:
        pass
    root.geometry("1100x760")
    root.minsize(980, 700)
    root.configure(bg=BG)

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    style.configure(".", background=BG, foreground=B_BLACK, font=("Segoe UI", 9))
    style.configure("TFrame", background=BG)
    style.configure("TLabelframe", background=BG, bordercolor=B_LINE, relief="solid")
    style.configure("TLabelframe.Label", background=BG, foreground=B_BLACK,
                    font=("Segoe UI", 10, "bold"))
    style.configure("TLabel", background=BG, foreground=B_BLACK)
    style.configure("TEntry", fieldbackground=BG, foreground=B_BLACK, bordercolor=B_LINE,
                    lightcolor=B_LINE, darkcolor=B_LINE, padding=4)
    style.map("TEntry", bordercolor=[("focus", B_BLUE)], lightcolor=[("focus", B_BLUE)])
    style.configure("TCheckbutton", background=BG, foreground=B_BLACK,
                    font=("Segoe UI", 9), focuscolor=BG)
    style.map("TCheckbutton", background=[("active", BG)])
    style.configure("TButton", background=BG, foreground=B_BLACK, bordercolor=B_LINE,
                    relief="solid", padding=(10, 5), font=("Segoe UI", 9))
    style.map("TButton", background=[("active", B_BLUE_20), ("pressed", B_BLUE_40)],
              bordercolor=[("active", B_BLUE)])
    style.configure("Accent.TButton", background=B_BLUE, foreground="#FFFFFF",
                    bordercolor=B_BLUE, relief="flat", padding=(14, 8),
                    font=("Segoe UI", 10, "bold"))
    style.map("Accent.TButton", background=[("active", B_BLUE_80), ("pressed", B_BLUE_60),
                                            ("disabled", B_BLUE_40)])
    style.configure("Treeview", background=BG, fieldbackground=BG, foreground=B_BLACK,
                    rowheight=26, borderwidth=0, font=("Segoe UI", 9))
    style.configure("Treeview.Heading", background=B_BLUE_20, foreground=B_BLACK,
                    font=("Segoe UI", 9, "bold"), relief="flat", borderwidth=0)
    style.map("Treeview", background=[("selected", B_BLUE_40)],
              foreground=[("selected", B_BLACK)])
    style.configure("TProgressbar", background=B_BLUE, troughcolor=B_LILAC_20,
                    bordercolor=BG, lightcolor=B_BLUE, darkcolor=B_BLUE,
                    thickness=14, borderwidth=0)
    style.configure("TScrollbar", background=B_BLUE_20, troughcolor=BG,
                    bordercolor=B_LINE, arrowcolor=B_BLACK)
    style.configure("TNotebook", background=BG, bordercolor=B_LINE)
    style.configure("TNotebook.Tab", background=B_BLUE_20, foreground=B_BLACK,
                    padding=(14, 6), font=("Segoe UI", 9, "bold"))
    style.map("TNotebook.Tab", background=[("selected", B_BLUE), ("active", B_BLUE_40)],
              foreground=[("selected", "#FFFFFF")])

    msgq = queue.Queue()
    state = {"items": {}, "iid_path": {}, "selected": "Kantar Gold", "cards": {},
             "tables": {}, "sel": {}}

    grad = tk.Canvas(root, height=6, bg=BG, bd=0, highlightthickness=0)
    grad.pack(fill="x")

    def draw_gradient(_e=None):
        grad.delete("all")
        w = grad.winfo_width()
        if w <= 1:
            return
        c1, c2 = (169, 115, 249), (255, 133, 45)
        for x in range(w):
            t = x / max(1, w - 1)
            r = int(c1[0] + (c2[0] - c1[0]) * t)
            g = int(c1[1] + (c2[1] - c1[1]) * t)
            b = int(c1[2] + (c2[2] - c1[2]) * t)
            grad.create_line(x, 0, x, 6, fill=f"#{r:02x}{g:02x}{b:02x}")
    grad.bind("<Configure>", draw_gradient)

    header = tk.Frame(root, bg=BG)
    header.pack(fill="x", padx=18, pady=(10, 2))
    tk.Label(header, text=GUI_NAME, bg=BG, fg=B_BLUE,
             font=("Segoe UI", 20, "bold")).pack(side="left")
    dots = tk.Canvas(header, width=64, height=14, bg=BG, bd=0, highlightthickness=0)
    dots.pack(side="right")
    dots.create_oval(2, 2, 12, 12, fill=B_BLUE, outline=B_BLUE)
    dots.create_oval(24, 2, 34, 12, fill=B_LILAC, outline=B_LILAC)
    dots.create_oval(46, 2, 56, 12, fill=B_ORANGE, outline=B_ORANGE)
    tk.Label(header, text=APP_BRAND, bg=BG, fg=B_BLACK,
             font=("Segoe UI", 16, "bold")).pack(side="right", padx=(0, 10))

    body = ttk.Frame(root, padding=18)
    body.pack(fill="both", expand=True)
    body.columnconfigure(0, weight=3, uniform="b")
    body.columnconfigure(1, weight=2, uniform="b")
    body.rowconfigure(0, weight=1)

    left = ttk.Frame(body)
    left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
    left.rowconfigure(1, weight=1, minsize=130)
    left.columnconfigure(0, weight=1)

    tk.Label(left, text="File Queue", bg=BG, fg=B_BLACK,
             font=("Segoe UI", 12, "bold")).grid(row=0, column=0, sticky="w")

    tree_wrap = ttk.Frame(left)
    tree_wrap.grid(row=1, column=0, sticky="nsew", pady=(4, 8))
    tree = ttk.Treeview(tree_wrap, columns=("n", "name", "tables", "status"),
                        show="headings", selectmode="extended", height=5)
    tree.heading("n", text="#")
    tree.heading("name", text="File Name")
    tree.heading("tables", text="Tables")
    tree.heading("status", text="Status")
    tree.column("n", width=40, anchor="center", stretch=False)
    tree.column("name", width=280, anchor="w")
    tree.column("tables", width=90, anchor="center", stretch=False)
    tree.column("status", width=100, anchor="w", stretch=False)
    vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")

    btnrow = ttk.Frame(left)
    btnrow.grid(row=2, column=0, sticky="w", pady=(0, 8))
    ttk.Button(btnrow, text="Browse Files...", command=lambda: add_files()).pack(side="left")
    ttk.Button(btnrow, text="Select Tables...", command=lambda: open_picker()).pack(side="left", padx=(6, 0))
    ttk.Button(btnrow, text="Remove Selected", command=lambda: remove_sel()).pack(side="left", padx=6)
    ttk.Button(btnrow, text="Clear List", command=lambda: clear_list()).pack(side="left")

    layout_var = tk.StringVar(value="single")
    lay = ttk.LabelFrame(left, text="Output layout", padding=10)
    lay.grid(row=3, column=0, sticky="ew", pady=(0, 8))
    ttk.Radiobutton(lay, text="All tables in one sheet (All_Tables)",
                    variable=layout_var, value="single").pack(anchor="w", pady=2)
    ttk.Radiobutton(lay, text="Multi sheet - one sheet per table (ToC links to each sheet)",
                    variable=layout_var, value="multi").pack(anchor="w", pady=2)

    opt_outer = ttk.LabelFrame(left, text="Options", padding=6)
    opt_outer.grid(row=4, column=0, sticky="ew", pady=(0, 8))
    opt_canvas = tk.Canvas(opt_outer, height=220, highlightthickness=0, bg=BG, bd=0)
    opt_sb = ttk.Scrollbar(opt_outer, orient="vertical", command=opt_canvas.yview)
    opt = ttk.Frame(opt_canvas, padding=4)
    opt.bind("<Configure>", lambda e: opt_canvas.configure(scrollregion=opt_canvas.bbox("all")))
    opt_win = opt_canvas.create_window((0, 0), window=opt, anchor="nw")
    opt_canvas.bind("<Configure>", lambda e: opt_canvas.itemconfigure(opt_win, width=e.width))
    opt_canvas.configure(yscrollcommand=opt_sb.set)
    opt_canvas.pack(side="left", fill="both", expand=True)
    opt_sb.pack(side="right", fill="y")

    def _on_opt_wheel(e):
        opt_canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
    for _w in (opt_outer, opt_canvas, opt):
        _w.bind("<Enter>", lambda _e: opt_canvas.bind_all("<MouseWheel>", _on_opt_wheel))
        _w.bind("<Leave>", lambda _e: opt_canvas.unbind_all("<MouseWheel>"))

    wave_var = tk.StringVar(value="AdHoc")
    side_mode_var = tk.StringVar(value="Join (1 col)")
    cell_filter_var = tk.StringVar(value="As is (All)")
    wave_row = ttk.Frame(opt)
    wave_row.pack(fill="x", pady=(0, 4))
    ttk.Label(wave_row, text="Wave:").pack(side="left")
    ttk.Entry(wave_row, textvariable=wave_var, width=18).pack(side="left", padx=(6, 12))
    ttk.Label(wave_row, text="Side nesting:").pack(side="left")
    side_combo = ttk.Combobox(wave_row, textvariable=side_mode_var,
                              values=list(SIDE_MODES.keys()), state="readonly", width=18)
    side_combo.pack(side="left", padx=6)
    cell_row = ttk.Frame(opt)
    cell_row.pack(fill="x", pady=(0, 6))
    ttk.Label(cell_row, text="Cell data:").pack(side="left")
    cell_combo = ttk.Combobox(cell_row, textvariable=cell_filter_var,
                              values=list(CELL_FILTERS.keys()), state="readonly", width=18)
    cell_combo.pack(side="left", padx=6)
    numbers_var = tk.BooleanVar(value=True)
    strip_pct_var = tk.BooleanVar(value=True)
    tom_gen_var = tk.BooleanVar(value=False)
    unpop_var = tk.BooleanVar(value=False)
    extra_var = tk.BooleanVar(value=False)
    open_var = tk.BooleanVar(value=True)
    keep_var = tk.BooleanVar(value=False)
    group_var = tk.BooleanVar(value=True)
    collapse_var = tk.BooleanVar(value=False)
    
    sig_test_var = tk.BooleanVar(value=False)
    sig_type_var = tk.StringVar(value="Point-to-Point Diff")
    sig_threshold_var = tk.StringVar(value="5%")
    sig_palette_var = tk.StringVar(value="Emerald & Crimson")
    sig_inc_var = tk.StringVar(value="#2E7D32")
    sig_dec_var = tk.StringVar(value="#C62828")
    sig_exclude_var = tk.StringVar(value="Unweighted Base, Weighted Base, Effective Base")
    sig_include_cols_var = tk.StringVar(value="")

    for t, v in [
            ("Convert numeric text to numbers (counts, percentages)", numbers_var),
            ("Remove % sign from data table values (keep in side labels)", strip_pct_var),
            ("Generate/populate tables via TOM before export (for Python-built MTDs)", tom_gen_var),
            ("Include unpopulated tables (layout only, no values)", unpop_var),
            ("Keep MTD table names in the ToC (do not renumber T1, T2, ...)", keep_var),
            ("Collapsible row groups per table (single sheet)", group_var),
            ("Start with the row groups collapsed", collapse_var),
            ("Add extra spec sheets (tables, elements, properties, routing script)", extra_var),
            ("Open Excel file when finished", open_var)]:
        ttk.Checkbutton(opt, text=t, variable=v).pack(anchor="w", pady=2)

    sig_frame = ttk.Frame(opt)
    sig_frame.pack(fill="x", pady=(6, 0))
    ttk.Checkbutton(sig_frame, text="Enable Sig Test", variable=sig_test_var).pack(side="left")

    sig_type_combo = ttk.Combobox(sig_frame, textvariable=sig_type_var,
                                  values=list(SIG_TYPES.keys()),
                                  state="disabled", width=23)
    sig_type_combo.pack(side="left", padx=(8, 6))

    threshold_combo = ttk.Combobox(sig_frame, textvariable=sig_threshold_var,
                                   values=["Any", "5%", "10%"],
                                   state="disabled", width=5)
    threshold_combo.pack(side="left")

    def on_sig_type_change(*_):
        st = SIG_TYPES.get(sig_type_var.get())
        if st == "diff":
            threshold_combo.configure(values=["Any", "5%", "10%"], width=7)
            if sig_threshold_var.get() not in ("Any", "5%", "10%"):
                sig_threshold_var.set("5%")
        elif st == "z_dual":
            threshold_combo.configure(values=["90%+95%"], width=9)
            sig_threshold_var.set("90%+95%")
        else:
            threshold_combo.configure(values=["90%", "95%", "99%"], width=7)
            if sig_threshold_var.get() not in ("90%", "95%", "99%"):
                sig_threshold_var.set("95%")

    sig_type_combo.bind("<<ComboboxSelected>>", on_sig_type_change)

    sig_colors_frame = ttk.Frame(opt)

    ttk.Label(sig_colors_frame, text="Colors:").pack(side="left", padx=(20, 4))
    sig_pal_combo = ttk.Combobox(sig_colors_frame, textvariable=sig_palette_var,
                                 values=list(SIG_PALETTES.keys()) + ["Custom"],
                                 state="readonly", width=18)
    sig_pal_combo.pack(side="left", padx=(0, 8))

    inc_btn = tk.Button(sig_colors_frame, text="Increase (+)", bg=sig_inc_var.get(),
                        fg="#FFFFFF", relief="solid", bd=1, padx=8, pady=1,
                        font=("Segoe UI", 8, "bold"), cursor="hand2")
    inc_btn.pack(side="left", padx=(0, 6))

    dec_btn = tk.Button(sig_colors_frame, text="Decrease (-)", bg=sig_dec_var.get(),
                        fg="#FFFFFF", relief="solid", bd=1, padx=8, pady=1,
                        font=("Segoe UI", 8, "bold"), cursor="hand2")
    dec_btn.pack(side="left")

    def refresh_sig_buttons():
        inc_bg, dec_bg = sig_inc_var.get(), sig_dec_var.get()
        inc_btn.configure(bg=inc_bg, fg=_contrast_text(inc_bg))
        dec_btn.configure(bg=dec_bg, fg=_contrast_text(dec_bg))

    def on_sig_palette(_e=None):
        pal = SIG_PALETTES.get(sig_palette_var.get())
        if pal:
            sig_inc_var.set(pal[0])
            sig_dec_var.set(pal[1])
            refresh_sig_buttons()

    def pick_sig_color(var):
        chosen = colorchooser.askcolor(color=var.get(), parent=root)[1]
        if chosen:
            var.set(chosen.upper())
            sig_palette_var.set("Custom")
            refresh_sig_buttons()

    sig_pal_combo.bind("<<ComboboxSelected>>", on_sig_palette)
    inc_btn.configure(command=lambda: pick_sig_color(sig_inc_var))
    dec_btn.configure(command=lambda: pick_sig_color(sig_dec_var))

    sig_exclude_frame = ttk.Frame(opt)
    ttk.Label(sig_exclude_frame, text="Exclude rows:").pack(side="left", padx=(20, 4))
    ttk.Entry(sig_exclude_frame, textvariable=sig_exclude_var, width=44).pack(side="left", fill="x", expand=True)

    sig_include_frame = ttk.Frame(opt)
    ttk.Label(sig_include_frame, text="Include cols:").pack(side="left", padx=(20, 4))
    ttk.Entry(sig_include_frame, textvariable=sig_include_cols_var, width=44).pack(side="left", fill="x", expand=True)

    def toggle_sig_test(*args):
        if sig_test_var.get():
            sig_type_combo.configure(state="readonly")
            threshold_combo.configure(state="readonly")
            on_sig_type_change()
            sig_colors_frame.pack(fill="x", pady=(4, 0))
            sig_exclude_frame.pack(fill="x", pady=(4, 0))
            sig_include_frame.pack(fill="x", pady=(4, 0))
            opt.update_idletasks()
            opt_canvas.configure(scrollregion=opt_canvas.bbox("all"))
            opt_canvas.yview_moveto(1.0)
        else:
            sig_type_combo.configure(state="disabled")
            threshold_combo.configure(state="disabled")
            sig_colors_frame.pack_forget()
            sig_exclude_frame.pack_forget()
            sig_include_frame.pack_forget()
            opt.update_idletasks()
            opt_canvas.configure(scrollregion=opt_canvas.bbox("all"))
            opt_canvas.yview_moveto(0.0)
    sig_test_var.trace_add("write", toggle_sig_test)

    cancel_event = threading.Event()
    runrow = ttk.Frame(left)
    runrow.grid(row=5, column=0, sticky="ew", pady=(2, 4))
    convert_btn = ttk.Button(runrow, text="Convert All", style="Accent.TButton")
    convert_btn.pack(side="left")
    cancel_btn = ttk.Button(runrow, text="Stop", state="disabled")
    cancel_btn.pack(side="left", padx=(6, 0))
    pb = ttk.Progressbar(runrow, maximum=100)
    pb.pack(side="left", fill="x", expand=True, padx=12)

    status_var = tk.StringVar(value="Add MTD files to the queue to begin.")
    tk.Label(left, textvariable=status_var, bg=BG, fg=B_GREY,
             font=("Segoe UI", 9)).grid(row=6, column=0, sticky="w")

    right_nb = ttk.Notebook(body)
    right_nb.grid(row=0, column=1, sticky="nsew")

    tab_themes = ttk.Frame(right_nb)
    tab_log = ttk.Frame(right_nb)
    right_nb.add(tab_themes, text="  Theme Gallery  ")
    right_nb.add(tab_log, text="  Log  ")

    tk.Label(tab_themes, text="Click a theme to apply it to all exported tables",
             bg=BG, fg=B_GREY, font=("Segoe UI", 9)).pack(anchor="w", padx=8, pady=(8, 4))
    canvas = tk.Canvas(tab_themes, highlightthickness=0, bg=BG, bd=0)
    sb = ttk.Scrollbar(tab_themes, orient="vertical", command=canvas.yview)
    grid = ttk.Frame(canvas)
    grid.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    win = canvas.create_window((0, 0), window=grid, anchor="nw")
    canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win, width=e.width))
    canvas.configure(yscrollcommand=sb.set)
    canvas.pack(side="left", fill="both", expand=True, padx=(8, 0))
    sb.pack(side="right", fill="y")

    def select(name):
        state["selected"] = name
        for n, (frame, _) in state["cards"].items():
            frame.configure(highlightbackground=B_BLUE if n == name else B_LINE,
                            highlightthickness=2 if n == name else 1)
        status_var.set(f"Theme selected: {name}")

    for idx, (name, c) in enumerate(THEMES.items()):
        r, col = divmod(idx, 2)
        card = tk.Frame(grid, bg=BG, relief="flat", highlightthickness=1,
                        highlightbackground=B_LINE, bd=0, cursor="hand2")
        card.grid(row=r, column=col, padx=6, pady=6, sticky="nsew")
        grid.columnconfigure(col, weight=1)
        h = tk.Label(card, text="Header 1", bg=c["header"], fg=c["on_header"],
                     font=("Segoe UI", 10, "bold"), height=2, width=16)
        h.pack(fill="x", padx=8, pady=(8, 0))
        s = tk.Label(card, text="Sub Header", bg=c["accent"], fg=c["on_accent"],
                     font=("Segoe UI", 9), height=2, width=16)
        s.pack(fill="x", padx=8)
        lbl = tk.Label(card, text=name, bg=BG, fg=B_BLACK,
                       font=("Segoe UI", 9, "bold"))
        lbl.pack(pady=(6, 8))
        for w in (card, h, s, lbl):
            w.bind("<Button-1>", lambda e, n=name: select(n))
        state["cards"][name] = (card, None)

    select("Kantar Gold")

    log_wrap = ttk.Frame(tab_log)
    log_wrap.pack(fill="both", expand=True, padx=8, pady=8)
    log_wrap.rowconfigure(0, weight=1)
    log_wrap.columnconfigure(0, weight=1)
    logbox = tk.Text(log_wrap, state="disabled", wrap="none",
                     font=("Consolas", 9), background=BG, foreground=B_BLACK,
                     bd=0, padx=8, pady=6,
                     highlightthickness=1, highlightbackground=B_LINE)
    lsb = ttk.Scrollbar(log_wrap, orient="vertical", command=logbox.yview)
    lsb_x = ttk.Scrollbar(log_wrap, orient="horizontal", command=logbox.xview)
    logbox.configure(yscrollcommand=lsb.set, xscrollcommand=lsb_x.set)
    logbox.grid(row=0, column=0, sticky="nsew")
    lsb.grid(row=0, column=1, sticky="ns")
    lsb_x.grid(row=1, column=0, sticky="ew")

    CHK_ON, CHK_OFF = "\u2611", "\u2610"

    def show_picker(path, tables):
        RENDER_CAP = 2000
        for t in tables:
            if "hay" not in t:
                t["hay"] = f"{t['name']} {t['title']} {t['base']}".lower()
        names_with_data = {t["name"] for t in tables if t["has_data"]}
        cur = state["sel"].get(path)
        sel = set(cur) if cur is not None else set(names_with_data)
        result = {"value": None}

        dlg = tk.Toplevel(root)
        dlg.title(f"Select tables  |  {os.path.basename(path)}")
        dlg.geometry(f"860x580+{max(0, root.winfo_rootx() + 60)}+{max(0, root.winfo_rooty() + 60)}")
        dlg.minsize(700, 440)
        dlg.configure(bg=BG)
        dlg.transient(root)
        dlg.grab_set()

        top = ttk.Frame(dlg, padding=(14, 12, 14, 4))
        top.pack(fill="x")
        ttk.Label(top, text="Search:").pack(side="left")
        query = tk.StringVar()
        ent = ttk.Entry(top, textvariable=query)
        ent.pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(top, text="Clear", command=lambda: query.set("")).pack(side="left")
        tk.Label(dlg, text="Type words to filter by table name, title or base. Click the box "
                           "(or press Space / double-click) to tick or untick.",
                 bg=BG, fg=B_GREY, font=("Segoe UI", 9)).pack(anchor="w", padx=16)

        wrap = ttk.Frame(dlg, padding=(14, 6, 14, 4))
        wrap.pack(fill="both", expand=True)
        cols = ("chk", "name", "title", "base", "data")
        pt = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended")
        for c, txt, w, anc in (("chk", "", 34, "center"), ("name", "Table", 90, "w"),
                               ("title", "Title", 400, "w"), ("base", "Base", 160, "w"),
                               ("data", "Values", 70, "center")):
            pt.heading(c, text=txt, anchor=anc)
            pt.column(c, width=w, anchor=anc, stretch=(c == "title"))
        psb = ttk.Scrollbar(wrap, orient="vertical", command=pt.yview)
        pt.configure(yscrollcommand=psb.set)
        pt.pack(side="left", fill="both", expand=True)
        psb.pack(side="right", fill="y")
        pt.tag_configure("nodata", foreground=B_GREY)

        shown = []
        count_var = tk.StringVar()
        pending = {"id": None}

        def refresh_count():
            extra = (f" (listing the first {RENDER_CAP:,} - refine the search to narrow it)"
                     if len(shown) > RENDER_CAP else "")
            count_var.set(f"{len(sel):,} selected of {len(tables):,}   |   "
                          f"{len(shown):,} match{extra}")

        def glyph(name):
            return CHK_ON if name in sel else CHK_OFF

        def populate(*_):
            pending["id"] = None
            pt.delete(*pt.get_children())
            shown[:] = filter_tables(tables, query.get())
            for t in shown[:RENDER_CAP]:
                pt.insert("", "end", iid=t["name"],
                          values=(glyph(t["name"]), t["name"], t["title"], t["base"],
                                  "Yes" if t["has_data"] else "No data"),
                          tags=() if t["has_data"] else ("nodata",))
            refresh_count()

        def schedule(*_):
            if pending["id"] is not None:
                dlg.after_cancel(pending["id"])
            pending["id"] = dlg.after(220, populate)

        def redraw_checks():
            for iid in pt.get_children():
                pt.set(iid, "chk", glyph(iid))
            refresh_count()

        def toggle(names):
            names = list(names)
            if not names:
                return
            if all(n in sel for n in names):
                sel.difference_update(names)
            else:
                sel.update(names)
            redraw_checks()

        def on_click(e):
            if pt.identify_region(e.x, e.y) == "cell" and pt.identify_column(e.x) == "#1":
                iid = pt.identify_row(e.y)
                if iid:
                    toggle([iid])
                    return "break"

        pt.bind("<Button-1>", on_click)
        pt.bind("<Double-1>", lambda e: (toggle(pt.selection()), "break")[1])
        pt.bind("<space>", lambda e: (toggle(pt.selection()), "break")[1])
        pt.bind("<Control-a>", lambda e: (pt.selection_set(pt.get_children()), "break")[1])
        query.trace_add("write", schedule)

        bar = ttk.Frame(dlg, padding=(14, 4, 14, 2))
        bar.pack(fill="x")

        def sel_matches(on):
            if on:
                sel.update(t["name"] for t in shown)
            else:
                sel.difference_update(t["name"] for t in shown)
            redraw_checks()

        def invert_matches():
            names = {t["name"] for t in shown}
            on = names - sel
            sel.difference_update(names)
            sel.update(on)
            redraw_checks()

        def data_only():
            sel.update(t["name"] for t in shown if t["has_data"])
            sel.difference_update(t["name"] for t in shown if not t["has_data"])
            redraw_checks()

        for txt, cmd in (("Select all matches", lambda: sel_matches(True)),
                         ("Clear matches", lambda: sel_matches(False)),
                         ("Invert matches", invert_matches),
                         ("With values only", data_only)):
            ttk.Button(bar, text=txt, command=cmd).pack(side="left", padx=(0, 6))
        tk.Label(bar, textvariable=count_var, bg=BG, fg=B_BLACK,
                 font=("Segoe UI", 9, "bold")).pack(side="right")

        foot = ttk.Frame(dlg, padding=(14, 8, 14, 12))
        foot.pack(fill="x")

        def ok():
            if not sel:
                messagebox.showwarning(GUI_NAME, "Tick at least one table.", parent=dlg)
                return
            result["value"] = set(sel)
            dlg.destroy()

        ttk.Button(foot, text="Cancel", command=dlg.destroy).pack(side="right")
        ttk.Button(foot, text="Use selection", style="Accent.TButton",
                   command=ok).pack(side="right", padx=8)
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        populate()
        ent.focus_set()
        root.wait_window(dlg)
        return result["value"]

    def tables_label(path):
        sel = state["sel"].get(path)
        if sel is None:
            return "All"
        return f"{len(sel)} / {len(state['tables'].get(path, []))}"

    def open_picker():
        iids = tree.selection() or (tuple(tree.get_children())
                                    if len(state["items"]) == 1 else ())
        if not iids:
            messagebox.showinfo(GUI_NAME, "Select a file in the queue first "
                                          "(or add one) to choose its tables.")
            return
        path = state["iid_path"].get(iids[0])
        if not path:
            return
        if path in state["tables"]:
            apply_picker(path)
            return
        status_var.set(f"Reading tables from {os.path.basename(path)}â€¦")
        pb.configure(mode="indeterminate")
        pb.start(12)

        def load():
            try:
                msgq.put(("tables", path, list_tables(path)))
            except Exception as exc:
                msgq.put(("tables_error", path, str(exc)))
        threading.Thread(target=load, daemon=True).start()

    def apply_picker(path):
        tables = state["tables"][path]
        status_var.set(f"{len(tables)} table(s) in {os.path.basename(path)}.")
        chosen = show_picker(path, tables)
        if chosen is None:
            return
        with_data = {t["name"] for t in tables if t["has_data"]}
        state["sel"][path] = None if chosen == with_data else chosen
        iid = state["items"].get(path)
        if iid:
            tree.set(iid, "tables", tables_label(path))
        status_var.set(f"{os.path.basename(path)}: "
                       + ("all tables with values" if state["sel"][path] is None
                          else f"{len(chosen)} table(s) selected"))

    def add_files():
        paths = filedialog.askopenfilenames(
            title="Select MTD files",
            filetypes=[("Dimensions MTD", "*.mtd"), ("XML", "*.xml"), ("All files", "*.*")])
        for p in paths:
            if p in state["items"]:
                continue
            n = len(state["items"]) + 1
            iid = tree.insert("", "end", values=(n, os.path.basename(p), "All", "Queued"))
            state["items"][p] = iid
            state["iid_path"][iid] = p

    def remove_sel():
        for iid in tree.selection():
            p = state["iid_path"].pop(iid, None)
            if p:
                state["items"].pop(p, None)
                state["tables"].pop(p, None)
                state["sel"].pop(p, None)
            tree.delete(iid)
        for i, (p, iid) in enumerate(state["items"].items(), start=1):
            tree.set(iid, "n", i)

    def clear_list():
        for iid in list(tree.get_children()):
            tree.delete(iid)
        state["items"].clear()
        state["iid_path"].clear()
        state["tables"].clear()
        state["sel"].clear()

    def append_log(text):
        logbox.configure(state="normal")
        logbox.insert("end", text + "\n")
        logbox.see("end")
        logbox.configure(state="disabled")

    def worker(files, kw, selections, iids, open_after):
        total = len(files)
        done = 0
        for p in files:
            if cancel_event.is_set():
                break
            iid = iids.get(p)
            dst = os.path.splitext(p)[0] + ".xlsx"
            if iid:
                msgq.put(("row", iid, "Runningâ€¦"))
            try:
                convert_mtd_to_excel(p, dst, log=lambda m: msgq.put(("log", m)),
                                     progress=None, table_names=selections.get(p),
                                     cancel_event=cancel_event, **kw)
                if iid:
                    msgq.put(("row", iid, "Done"))
                msgq.put(("log", f"OK  {os.path.basename(p)} -> {dst}"))
                if open_after:
                    msgq.put(("open", dst))
            except ConversionCancelled:
                if iid:
                    msgq.put(("row", iid, "Stopped"))
                msgq.put(("log", f"STOPPED {os.path.basename(p)} (cancelled by user)"))
                msgq.put(("batch_cancelled", done))
                return
            except Exception as exc:
                if iid:
                    msgq.put(("row", iid, "Error"))
                msgq.put(("log", f"ERROR {os.path.basename(p)}: {exc}"))
            done += 1
            msgq.put(("progress", int(100 * done / total)))
        if cancel_event.is_set():
            msgq.put(("batch_cancelled", done))
        else:
            msgq.put(("batch_done", total))

    def start():
        files = list(state["items"].keys())
        if not files:
            messagebox.showwarning(GUI_NAME, "The queue is empty. Use Browse Filesâ€¦ first.")
            return
        cancel_event.clear()
        convert_btn.configure(state="disabled")
        cancel_btn.configure(state="normal")
        pb["value"] = 0
        status_var.set(f"Converting {len(files)} file(s)â€¦")
        logbox.configure(state="normal")
        logbox.delete("1.0", "end")
        logbox.configure(state="disabled")
        right_nb.select(tab_log)
        kw = dict(wave=wave_var.get().strip() or "AdHoc",
                  include_unpopulated=unpop_var.get(), extra_sheets=extra_var.get(),
                  convert_numbers=numbers_var.get(),
                  layout=layout_var.get(),
                  theme=state["selected"], keep_mtd_names=keep_var.get(),
                  group_rows=group_var.get(), collapse_groups=collapse_var.get(),
                  sig_test=sig_test_var.get(),
                  sig_threshold=sig_threshold_var.get(),
                  sig_inc_color=sig_inc_var.get(),
                  sig_dec_color=sig_dec_var.get(),
                  sig_exclude=sig_exclude_var.get(),
                  sig_include_cols=sig_include_cols_var.get(),
                  sig_type=SIG_TYPES.get(sig_type_var.get(), "diff"),
                  side_mode=SIDE_MODES.get(side_mode_var.get(), "join"),
                  strip_pct=strip_pct_var.get(),
                  cell_filter=CELL_FILTERS.get(cell_filter_var.get(), "all"),
                  generate_tom_tables=tom_gen_var.get())
        selections = {p: state["sel"].get(p) for p in files}
        iids = dict(state["items"])
        threading.Thread(target=worker, args=(files, kw, selections, iids, open_var.get()),
                         daemon=True).start()

    def poll():
        try:
            while True:
                kind, payload, *extra = msgq.get_nowait()
                if kind == "log":
                    append_log(payload)
                elif kind == "progress":
                    pb["value"] = payload
                elif kind == "row":
                    tree.set(payload, "status", extra[0])
                elif kind == "tables":
                    pb.stop()
                    pb.configure(mode="determinate")
                    pb["value"] = 0
                    state["tables"][payload] = extra[0]
                    apply_picker(payload)
                elif kind == "tables_error":
                    pb.stop()
                    pb.configure(mode="determinate")
                    pb["value"] = 0
                    status_var.set("Could not read tables.")
                    messagebox.showerror(GUI_NAME, f"Could not read the tables:\n{extra[0]}")
                elif kind == "open":
                    try:
                        if sys.platform.startswith("win"):
                            os.startfile(payload)
                        elif sys.platform == "darwin":
                            os.system(f'open "{payload}"')
                        else:
                            os.system(f'xdg-open "{payload}" >/dev/null 2>&1 &')
                    except Exception:
                        pass
                elif kind == "batch_done":
                    convert_btn.configure(state="normal")
                    cancel_btn.configure(state="disabled")
                    status_var.set(f"Batch complete: {payload} file(s) processed.")
                elif kind == "batch_cancelled":
                    convert_btn.configure(state="normal")
                    cancel_btn.configure(state="disabled")
                    status_var.set(f"Conversion stopped ({payload} file(s) completed).")
        except queue.Empty:
            pass
        root.after(100, poll)

    def stop_batch():
        cancel_event.set()
        cancel_btn.configure(state="disabled")
        status_var.set("Stoppingâ€¦")

    convert_btn.configure(command=start)
    cancel_btn.configure(command=stop_batch)
    poll()
    root.mainloop()


if __name__ == "__main__":
    argv = sys.argv[1:]
    args = [a for a in argv if not a.startswith("--")]
    flags = [a for a in argv if a.startswith("--")]
    wave = "AdHoc"
    if "--wave" in argv:
        i = argv.index("--wave")
        if i + 1 < len(argv):
            wave = argv[i + 1]
            args = [a for a in args if a != wave]
    theme = "Kantar Gold"
    if "--theme" in argv:
        i = argv.index("--theme")
        if i + 1 < len(argv):
            theme = argv[i + 1]
            args = [a for a in args if a != theme]
    table_names = None
    if "--tables" in argv:
        i = argv.index("--tables")
        if i + 1 < len(argv):
            spec = argv[i + 1]
            args = [a for a in args if a != spec]
            table_names = parse_table_spec(spec)
    sig_type_cli = "diff"
    if "--sig-type" in argv:
        i = argv.index("--sig-type")
        if i + 1 < len(argv):
            sig_type_cli = argv[i + 1]
            args = [a for a in args if a != sig_type_cli]
    sig_threshold_cli = "95%" if sig_type_cli != "diff" else "5%"
    if "--sig-threshold" in argv:
        i = argv.index("--sig-threshold")
        if i + 1 < len(argv):
            sig_threshold_cli = argv[i + 1]
            args = [a for a in args if a != sig_threshold_cli]

    if "--list-tables" in flags and args:
        for t in list_tables(args[0]):
            print(f"{t['name']}\t{'data' if t['has_data'] else 'no data'}\t{t['title']}")
        sys.exit(0)
    if args:
        src = args[0]
        dst = args[1] if len(args) > 1 else os.path.splitext(src)[0] + ".xlsx"
        convert_mtd_to_excel(src, dst, wave=wave,
                             include_unpopulated="--all-tables" in flags,
                             extra_sheets="--extra-sheets" in flags,
                             convert_numbers="--keep-text" not in flags,
                             layout="multi" if "--multi-sheet" in flags else "single",
                             theme=theme,
                             keep_mtd_names="--keep-mtd-names" in flags,
                             table_names=table_names,
                             group_rows="--no-groups" not in flags,
                             collapse_groups="--collapse-groups" in flags,
                             sig_test="--sig-test" in flags,
                             sig_threshold=sig_threshold_cli,
                             sig_type=sig_type_cli,
                             strip_pct="--keep-pct" not in flags,
                             cell_filter=("counts" if "--counts-only" in flags else ("percent" if "--percent-only" in flags else "all")),
                             generate_tom_tables="--generate-tom" in flags)
    else:
        run_gui()