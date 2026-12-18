"""
MTD Table Generator  -  builds an IBM SPSS Dimensions .mtd from an Excel spec.

Excel "Tables" sheet : col A = Variables, col B = Table Titles, row 1 = header
Excel "Banner" sheet : col A = Over titling / group  (merged cells OK)
                       col B = Sub break text
                       col C = Banner definition  e.g.  "Q019 - Sex = 1"
                       A row with "Total" in col A (or "-" in col C) = Total column

Requirements:  pip install PyQt5 pywin32 openpyxl
"""
import os
import re
import sys
import traceback

from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QIcon
from PyQt5.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QFileDialog, QFrame, QGridLayout,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QSpinBox, QSplitter,
    QTableWidget, QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)

from openpyxl import load_workbook

APP_TITLE = "MTD Table Generator"
NO_BANNER = "(none - toplines only)"
FIRST_ROW = 2   # banner sheet is always read from row 2 to the end

DARK_QSS = """
* { font-family: 'Segoe UI'; font-size: 10pt; color: #e6e6e6; }
QMainWindow, QWidget#root { background-color: #14171c; }
QFrame#card {
    background-color: #1c2027; border: 1px solid #2a2f38; border-radius: 8px;
}
QLabel#title { font-size: 17pt; font-weight: 600; color: #ffffff; }
QLabel#subtitle { color: #8b93a1; }
QLabel#section { font-weight: 600; color: #4da3ff; letter-spacing: 1px; }
QLabel#field { color: #aab2c0; }
QLineEdit, QComboBox, QSpinBox {
    background-color: #12151a; border: 1px solid #2f3541; border-radius: 5px;
    padding: 6px 8px; selection-background-color: #2f6feb;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus { border: 1px solid #4da3ff; }
QLineEdit:disabled, QComboBox:disabled { color: #626a78; background-color: #181b21; }
QComboBox::drop-down { border: none; width: 22px; }
QComboBox QAbstractItemView {
    background-color: #1c2027; border: 1px solid #2f3541;
    selection-background-color: #2f6feb;
}
QPushButton {
    background-color: #272d37; border: 1px solid #343b48; border-radius: 5px;
    padding: 7px 14px;
}
QPushButton:hover { background-color: #303845; border-color: #4da3ff; }
QPushButton:pressed { background-color: #1f242d; }
QPushButton:disabled { color: #626a78; background-color: #1d2128; border-color: #262b33; }
QPushButton#primary {
    background-color: #2f6feb; border: 1px solid #2f6feb; color: #ffffff;
    font-weight: 600; padding: 9px 22px;
}
QPushButton#primary:hover { background-color: #4a85f5; }
QPushButton#primary:disabled { background-color: #24324f; border-color: #24324f; color: #7f8aa3; }
QCheckBox { spacing: 8px; }
QCheckBox::indicator {
    width: 16px; height: 16px; border: 1px solid #3a4150; border-radius: 3px;
    background: #12151a;
}
QCheckBox::indicator:checked { background: #2f6feb; border-color: #2f6feb; }
QTabWidget::pane { border: 1px solid #2a2f38; border-radius: 5px; top: -1px; }
QTabBar::tab {
    background: #1f242d; color: #aab2c0; padding: 7px 16px; margin-right: 2px;
    border: 1px solid #2a2f38; border-bottom: none;
    border-top-left-radius: 5px; border-top-right-radius: 5px;
}
QTabBar::tab:selected { background: #2f6feb; color: #ffffff; border-color: #2f6feb; }
QTabBar::tab:hover:!selected { background: #2a303b; }
QTableWidget {
    background-color: #12151a; alternate-background-color: #171b21;
    gridline-color: #232832; border: none;
    selection-background-color: #26447f;
}
QHeaderView::section {
    background-color: #1f242d; color: #aab2c0; padding: 6px;
    border: none; border-right: 1px solid #2a2f38; border-bottom: 1px solid #2a2f38;
    font-weight: 600;
}
QPlainTextEdit {
    background-color: #0e1014; border: 1px solid #2a2f38; border-radius: 5px;
    font-family: Consolas; font-size: 9.5pt; color: #c9d1d9;
}
QProgressBar {
    background-color: #12151a; border: 1px solid #2a2f38; border-radius: 5px;
    text-align: center; height: 18px;
}
QProgressBar::chunk { background-color: #2f6feb; border-radius: 4px; }
QScrollBar:vertical { background: #14171c; width: 10px; margin: 0; }
QScrollBar::handle:vertical { background: #323945; border-radius: 5px; min-height: 24px; }
QScrollBar::handle:vertical:hover { background: #404959; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar:horizontal { background: #14171c; height: 10px; }
QScrollBar::handle:horizontal { background: #323945; border-radius: 5px; min-width: 24px; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }
QSplitter::handle { background-color: #14171c; }
QDialog, QMessageBox { background-color: #1c2027; }
QMessageBox QLabel, QDialog QLabel { color: #e6e6e6; background: transparent; }
QMessageBox QPushButton { min-width: 84px; }
QToolTip { background-color: #1c2027; color: #e6e6e6; border: 1px solid #343b48; }
"""

# ----------------------------------------------------------------------------
# Excel + expression helpers
# ----------------------------------------------------------------------------
PREFIX_RE = re.compile(r"\bQ\d+\s*-\s*", re.I)                 # "Q019 - " question-id prefix
CAT_RE = re.compile(r"\b([A-Za-z_][\w\.]*(?:\[[^\]]*\])*)\s*(=|<>)\s*(?!\{)([A-Za-z_]\w*|\d+)\b(?!\s*[\(\.])")
KEYWORDS = {"and", "or", "not", "true", "false", "null"}
ANCHOR_RE = re.compile(r"^\s*([A-Za-z_][\w\.]*(?:\[[^\]]*\])*)")


def _s(v):
    return "" if v is None else str(v).strip()


def read_table_list(path, sheet):
    """Return [(variable, title), ...] skipping the header and blank rows."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet}' not found. Available: {wb.sheetnames}")
        items = []
        for row in wb[sheet].iter_rows(min_row=2, max_col=2, values_only=True):
            var, title = _s(row[0]), _s(row[1])
            if not var:
                continue
            items.append((var, title or var))
        return items
    finally:
        wb.close()


def read_banner(path, sheet, first_row=2):
    """
    Return (has_total, total_defn, groups) where groups = [{"title": str, "rows": [(label, definition)]}].
    Col A over-title is forward-filled for merged cells: a new group starts whenever col A has text.
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet}' not found. Available: {wb.sheetnames}")
        has_total, total_defn, groups, current = False, "", [], None
        for row in wb[sheet].iter_rows(min_row=first_row, max_col=3, values_only=True):
            row = tuple(row) + (None,) * (3 - len(row))
            a, b, c = _s(row[0]), _s(row[1]), _s(row[2])
            if not (a or b or c):
                continue
            # header row(s) such as "Over titling/Top break text | Sub break text | Banner Definition"
            if "over titling" in a.lower() or "banner definition" in c.lower():
                continue
            if a.lower().startswith("total") or (b == "-" and c in ("", "-")):
                has_total, current = True, None
                if re.search(r"[=<>]", c):
                    total_defn = c          # e.g. "comp = completed"
                continue
            if a:
                current = {"title": a, "rows": []}
                groups.append(current)
            # a real definition always contains a comparison operator
            if current is None or not re.search(r"[=<>]", c):
                continue
            current["rows"].append((b or c, c))
        return has_total, total_defn, [g for g in groups if g["rows"]]
    finally:
        wb.close()


def clean_expr(defn, cat_codes=True):
    """
    'Sex = _1'            -> 'Sex = {_1}'
    'comp = completed'    -> 'comp = {completed}'
    'Q042 - S3B = 1'      -> 'S3B = {_1}'
    'Age >= 18 AND  Age <= 24' -> 'Age >= 18 AND Age <= 24'   (numeric comparisons untouched)
    """
    e = PREFIX_RE.sub("", defn.strip())
    e = re.sub(r"\s+", " ", e)

    if cat_codes:
        def wrap(m):
            var, op, rhs = m.groups()
            if rhs.lower() in KEYWORDS:
                return m.group(0)
            if rhs.isdigit():
                rhs = "_" + rhs
            return f"{var} {op} {{{rhs}}}"
        e = CAT_RE.sub(wrap, e)
    return e


def anchor_var(expr):
    m = ANCHOR_RE.match(expr)
    return m.group(1) if m else None


def _q(text):
    return text.replace('"', '""')


def build_banner(has_total, total_defn, groups, cat_codes=True):
    """
    Build candidate TOM banner expressions.
    Returns (variants, preview_rows, anchor_vars)
      variants     = [(label, banner_expression, group_titles), ...]
      preview_rows = [(group, label, definition, expression)]
    group_titles are applied to the Top axis after the table is created.
    """
    axes, preview, anchors = [], [], set()
    first_anchor = None
    for gi, g in enumerate(groups, start=1):
        elems, anchor = [], None
        for si, (label, defn) in enumerate(g["rows"], start=1):
            expr = clean_expr(defn, cat_codes)
            anchor = anchor or anchor_var(expr)
            elems.append(f'G{gi}_{si} "{_q(label)}" expression("{_q(expr)}")')
            preview.append((g["title"], label, defn, expr))
        if not anchor:
            continue
        first_anchor = first_anchor or anchor
        anchors.add(anchor.lower())
        axes.append((anchor, g["title"], ", ".join(elems)))

    if not axes:
        return [], preview, anchors

    # Total column: its own filter (e.g. "comp = completed") or a plain base()
    total_part = None
    if has_total:
        if total_defn:
            texpr = clean_expr(total_defn, cat_codes)
            tanchor = anchor_var(texpr) or first_anchor
            total_part = f'{tanchor}{{Total "Total" expression("{_q(texpr)}")}}'
            preview.insert(0, ("Total", "Total", total_defn, texpr))
        else:
            total_part = f'{first_anchor}{{Total "Total" base()}}'
            preview.insert(0, ("Total", "Total", "-", "base()"))

    def make(with_total):
        parts, titles = [], []
        if with_total and total_part:
            parts.append(total_part)
            titles.append("Total")
        for anchor, title, elems in axes:
            parts.append(f"{anchor}{{{elems}}}")
            titles.append(title)
        return " + ".join(parts), titles

    variants = []
    for lab, wt in [("with Total", True), ("without Total", False)]:
        if wt and not total_part:
            continue
        expr, titles = make(wt)
        variants.append((lab, expr, titles))
    return variants, preview, anchors


def _msg(e):
    """Readable text from a pywin32 com_error."""
    try:
        info = getattr(e, "excepinfo", None)
        if info and len(info) > 2 and info[2]:
            return str(info[2])
    except Exception:
        pass
    return str(e)


def _norm(text):
    """'Unweighted Base' / 'unweighted_base' -> 'unweightedbase'"""
    return re.sub(r"[\s_]+", "", _s(text)).lower()


def _items(coll):
    """List the members of a TOM collection whether it is 0- or 1-based."""
    try:
        n = int(coll.Count)
    except Exception:
        return []
    out = []
    for i in range(n):
        try:
            out.append(coll.Item(i))
        except Exception:
            out = []
            break
    if len(out) != n:
        out = []
        for i in range(1, n + 1):
            try:
                out.append(coll.Item(i))
            except Exception:
                break
    return out


def safe_name(index, var):
    name = f"T{index:03d}_{var}"
    for ch in ".[]{}(),; -":
        name = name.replace(ch, "_")
    return re.sub(r"_+", "_", name).strip("_")


# ----------------------------------------------------------------------------
# Worker thread (COM must be initialised inside the thread that uses it)
# ----------------------------------------------------------------------------
class BuildWorker(QThread):
    log = pyqtSignal(str)
    progress = pyqtSignal(int, int)
    done = pyqtSignal(bool, str)

    def __init__(self, mdd, ddf, items, banner_variants, out_path, skip_vars, hide_names, expand_grids,
                 weight_mode, weight_var, parent=None):
        super().__init__(parent)
        self.mdd, self.ddf, self.items = mdd, ddf, items
        self.banner_variants, self.out_path, self.skip_vars = banner_variants, out_path, skip_vars
        self.hide_names = hide_names          # normalised element names/labels to hide in the Top axis
        self.expand_grids = expand_grids      # grid/loop variables -> grid table + one table per iteration
        self.mdm = None                       # MDM.Document, kept for iteration lookups
        self.weight_mode = weight_mode        # "as_is" | "weighted" | "unweighted"
        self.weight_var = weight_var          # blank = auto-detect
        self._wvar = ""
        self._cn = None                       # ADODB connection (distinct values of numeric variables)
        self._vals = {}                       # path -> sorted distinct numeric values
        self.codes_ok = None                  # None = untested, False = '.Codes' not available here
        self.prefer_path = False              # True = let TOM load the MDD itself (retry mode)
        self._grid_pat = 0                    # last accepted grid-table pattern
        self._logged = set()

    def _make_doc(self):
        import win32com.client
        from win32com.client import gencache
        try:
            return gencache.EnsureDispatch("TOM.Document")
        except Exception:
            return win32com.client.Dispatch("TOM.Document")

    def _open_data(self, doc):
        import win32com.client
        ds = doc.DataSet
        mdm_attempts, path_attempts = [], []

        try:
            mdm = win32com.client.Dispatch("MDM.Document")
            mdm.Open(self.mdd, "{..}", 1)  # 1 = oREAD  (also used for iteration/field lookups)
            self.mdm = mdm
            if self.ddf:
                mdm_attempts.append(("MDM object + DSC + DDF",
                                     lambda: ds.Load(mdm, "mrDataFileDsc", self.ddf)))
            else:
                mdm_attempts.append(("MDM object only", lambda: ds.Load(mdm)))
        except Exception as e:
            self.log.emit(f"[info] MDM.Document open failed: {e}")

        if self.ddf:
            path_attempts.append(("path + DSC + DDF",
                                  lambda: ds.Load(self.mdd, "mrDataFileDsc", self.ddf)))
            path_attempts.append(("path + DSC + DDF + project",
                                  lambda: ds.Load(self.mdd, "mrDataFileDsc", self.ddf, "")))
        else:
            path_attempts.append(("path only", lambda: ds.Load(self.mdd)))

        # prefer_path: let TOM open the MDD itself (this is how the TOM designer loads it)
        attempts = path_attempts + mdm_attempts if self.prefer_path else mdm_attempts + path_attempts

        last_err = None
        for label, fn in attempts:
            try:
                fn()
                self.log.emit(f"[OK] Load worked with: {label}")
                return
            except Exception as e:
                last_err = e
                self.log.emit(f"[FAIL] {label}: {e}")
        raise RuntimeError(f"All Load attempts failed. Last error: {last_err}")

    # -- grid / loop variables ----------------------------------------------
    GRID_RE = re.compile(r"^(.*?)\[\.\.\]\.(.+)$")          # Loop[..].Child
    # (pattern, swapped?)  "side * top": side = Loop[..].Child, top = the loop (iterations)
    GRID_PATTERNS = [
        ("{path} * {loop}", False),
        ("{path} * {loop}{{..}}", False),
        ("{loop} * {path}", True),        # last resort: gives side/top swapped, always warned about
    ]

    def _find_field(self, path):
        if self.mdm is None:
            return None
        try:
            return self.mdm.Fields.Item(path)
        except Exception:
            pass
        try:                                   # step down a dotted path
            coll, cur = self.mdm.Fields, None
            for part in path.split("."):
                cur = coll.Item(re.sub(r"\[[^\]]*\]", "", part))      # Loop[..] / Loop[{_1}] -> Loop
                coll = cur.Fields
            return cur
        except Exception:
            return None

    def _iterations(self, loop):
        """[(iteration name, label)] of a categorical loop/grid; [] when unavailable."""
        fld = self._find_field(loop)
        if fld is None:
            return []
        for attr in ("Categories", "Elements"):
            try:
                out = []
                for c in _items(getattr(fld, attr)):
                    nm = _s(c.Name)
                    try:
                        lb = _s(c.Label)
                    except Exception:
                        lb = ""
                    out.append((nm, lb or nm))
                if out:
                    return out
            except Exception:
                continue
        return []

    def _grid_target(self, var):
        """(loop, child) when var is a grid/loop reference, else None."""
        m = self.GRID_RE.match(var)
        if m:
            return m.group(1), m.group(2)
        fld = self._find_field(var)            # bare loop name with a single child field
        if fld is not None:
            try:
                kids = _items(fld.Fields)
                if len(kids) == 1 and self._iterations(var):
                    return var, _s(kids[0].Name)
            except Exception:
                pass
        return None

    def _build_jobs(self, items):
        """
        Work list of (table name, kind, payload, title).
        A grid/loop variable becomes: 1) the grid table (iterations x child, no banner),
        2) one table per iteration, Loop[{iteration}].Child, against the banner.
        """
        jobs = []
        for i, (var, title) in enumerate(items, start=1):
            base = safe_name(i, var)
            tgt = self._grid_target(var) if self.expand_grids else None
            if tgt:
                loop, child = tgt
                its = self._iterations(loop)
                if its:
                    self.log.emit(f"[grid] {var}: loop '{loop}', child '{child}', {len(its)} iteration(s)")
                    jobs.append((base + "_GRID", "grid", (loop, child), title))
                    for k, (nm, lb) in enumerate(its, start=1):
                        jobs.append((f"{base}_{k:02d}", "side", f"{loop}[{{{nm}}}].{child}", f"{title} : {lb}"))
                    continue
                self.log.emit(f"[grid] {var}: iterations not found in the MDD - tabulated as a normal variable")
            jobs.append((base, "side", var, title))
        return jobs

    def _add_grid_table(self, doc, name, loop, child, title):
        """Grid table; numeric children get an explicit axis expression. Returns (table, note)."""
        path = f"{loop}[..].{child}"
        order = sorted(range(len(self.GRID_PATTERNS)), key=lambda k: k != self._grid_pat)
        err = None
        for k in order:
            pat, swapped = self.GRID_PATTERNS[k]
            attempts = [(pat.format(loop=loop, child=child, path=path), "")]
            plain_failed_on_axis = False
            i = 0
            while i < len(attempts):
                expr, note = attempts[i]
                i += 1
                try:
                    tbl = doc.Tables.AddNew(name, expr, title)
                except Exception as e:
                    err = e
                    if "axis expression" in _msg(e).lower():
                        if not plain_failed_on_axis and not note:
                            plain_failed_on_axis = True      # numeric child: retry with explicit axes
                            for side, nnote in self._numeric_candidates(path):
                                attempts.append((pat.format(loop=loop, child=child, path=side), nnote))
                        continue
                    self._note_codes_missing(note, e)
                    if not (note == "numeric codes" and self.codes_ok is False):
                        self._once(f"grid_err_{k}_{note}", f"[grid] rejected '{expr[:160]}': {_msg(e)}")
                    if note:
                        continue                               # numeric form rejected: try the simpler one
                    break                                      # different problem: next pattern
                if f"grid_ok_{k}_{note}" not in self._logged:
                    self._logged.add(f"grid_ok_{k}_{note}")
                    self.log.emit(f"[grid] table expression accepted: {expr}")
                    if swapped:
                        self.log.emit("[grid] WARNING: TOM only accepted the swapped form, so side and top are "
                                      "flipped. Send the '[grid] rejected' lines above so this can be fixed.")
                self._grid_pat = k
                return tbl, note
        raise err

    # -- weights -------------------------------------------------------------
    def _detect_weight(self):
        """Best-effort guess of the weight variable from the MDD field names."""
        if self.mdm is None:
            return ""
        try:
            names = [_s(f.Name) for f in _items(self.mdm.Fields)]
        except Exception:
            return ""
        exact = {"weight", "weights", "wt", "wgt", "weighting", "finalweight"}
        for n in names:
            if n.lower() in exact:
                return n
        for n in names:
            if re.match(r"(?i)^(weight|wgt|wt)", n):
                return n
        return ""

    def _apply_weight(self, tbl):
        if self.weight_mode == "as_is":
            return
        value = self._wvar if self.weight_mode == "weighted" else ""
        try:
            tbl.Weight = value
        except Exception as e:
            self._once("weight_err", f"[weight] could not set the table weight: {_msg(e)}\n"
                                     f"        members with 'weight': {self._members(tbl, ('weight',))}")

    # -- banner probe / table creation --------------------------------------
    def _pick_variant(self, doc, variants):
        """Test each banner variant on its own (as a table with only that axis) and keep the first TOM accepts."""
        for label, bexpr, titles in variants:
            if label == "single variable":
                return (label, bexpr, titles)
            probe = "zz_probe_banner"
            try:
                doc.Tables.AddNew(probe, bexpr, "probe")
            except Exception as e:
                self.log.emit(f"[banner] rejected ({label}): {_msg(e)}")
                continue
            try:
                doc.Tables.Remove(probe)
            except Exception as e:
                self.log.emit(f"[warn] could not remove probe table '{probe}': {_msg(e)}")
            self.log.emit(f"[banner] accepted: {label}")
            self.log.emit(f"[banner] {bexpr}")
            return (label, bexpr, titles)
        return None

    # -- numeric variables: one row per distinct value ----------------------
    def _ado(self):
        if self._cn is not None:
            return self._cn
        import win32com.client
        if not self.ddf:
            raise RuntimeError("a DDF is needed to read the values of numeric variables")
        cn = win32com.client.Dispatch("ADODB.Connection")
        cn.Open('Provider=mrOleDB.Provider.2;Data Source=mrDataFileDsc;'
                f'Location="{self.ddf}";Initial Catalog="{self.mdd}";Mode=Read;'
                'MR Init MDM Access=1;MR Init Category Names=1')
        self._cn = cn
        return cn

    def _expand_cols(self, path):
        """Concrete column names: every [..] replaced by each iteration, recursively (nested loops)."""
        i = path.find("[..]")
        if i < 0:
            return [path]
        prefix, rest = path[:i], path[i + 4:]
        cols = []
        for n, _lb in self._iterations(prefix):
            cols += self._expand_cols(f"{prefix}[{{{n}}}]{rest}")
        return cols

    def _values(self, path):
        """Sorted distinct numeric values of a field (all iterations for Loop[..].Child); None if unreadable."""
        if path in self._vals:
            return self._vals[path]
        import math
        vals = None
        try:
            cols = self._expand_cols(path)
            if not cols:
                raise RuntimeError("iterations of the loop were not found")
            res = self._ado().Execute(f"SELECT {', '.join(cols)} FROM VDATA")
            rs = res[0] if isinstance(res, tuple) else res
            seen = set()
            if not rs.EOF:
                for col in rs.GetRows():
                    for v in col:
                        try:
                            f = float(v)
                        except Exception:
                            continue
                        if math.isfinite(f):
                            seen.add(int(f) if f == int(f) else f)
            vals = sorted(seen)
            self.log.emit(f"[values] {path}: {len(vals)} distinct value(s)")
        except Exception as e:
            self._once(f"values_err_{path}", f"[values] could not read the values of '{path}': {_msg(e)}")
        self._vals[path] = vals
        return vals

    def _value_axes(self, path):
        """Candidate axis expressions listing every value as its own row (expression elements)."""
        vals = self._values(path)
        if not vals:
            return []
        if len(vals) > 400:
            self._once(f"cap_{path}", f"[values] {path} has {len(vals)} distinct values - using the first 400")
            vals = vals[:400]
        refs = [path]
        if "[" in path:                            # loop / nested loop: try the innermost field name first
            leaf = re.sub(r"^.*\]\.", "", path)                 # text after the last subscript
            bare = re.sub(r"\[[^\]]*\]", "", path)             # A[..].B[..].C -> A.B.C
            refs = []
            for r in (leaf, path, bare):
                if r not in refs:
                    refs.append(r)
        axes = []
        for ref in refs:
            elems = ", ".join(f'V{i} "{v}" expression("{ref} = {v}")' for i, v in enumerate(vals))
            axes.append(f"{path}{{{elems}}}")
        return axes

    def _numeric_candidates(self, path):
        """[(axis expression, note)] to try for a numeric field, best first."""
        out = []
        if self.codes_ok is not False:
            out.append((f"{path}.Codes", "numeric codes"))
        out += [(axis, "numeric values") for axis in self._value_axes(path)]
        return out

    def _note_codes_missing(self, note, e):
        m = _msg(e).lower()
        if note == "numeric codes" and ".codes" in m and "does not exist" in m:
            self.codes_ok = False

    def _add(self, doc, name, var, bexpr, title):
        """AddNew with a numeric-variable fallback. Returns (table, note)."""
        def make(side):
            return f"{side} * ({bexpr})" if bexpr else side

        try:
            return doc.Tables.AddNew(name, make(var), title), ""
        except Exception as e:
            err = e
            if "axis expression" not in _msg(e).lower():
                raise
        for side, note in self._numeric_candidates(var):
            try:
                return doc.Tables.AddNew(name, make(side), title), note
            except Exception as e2:
                err = e2
                self._note_codes_missing(note, e2)
        raise err

    # -- post-processing of the Top axis ------------------------------------
    def _once(self, key, msg):
        if key not in self._logged:
            self._logged.add(key)
            self.log.emit(msg)

    @staticmethod
    def _members(obj, keys):
        try:
            return [m for m in dir(obj)
                    if not m.startswith("_") and any(k in m.lower() for k in keys)]
        except Exception:
            return []

    def _post(self, tbl, titles):
        """Apply over-titles to the Top sub-axes and hide unwanted elements (Base etc.)."""
        try:
            top = None
            for ax in _items(tbl.Axes):
                try:
                    if _s(ax.Name).lower() == "top":
                        top = ax
                        break
                except Exception:
                    pass
            if top is None:
                self._once("post_top", "[post] Top axis not found; labels/hiding not applied "
                                       f"(Axes members: {self._members(tbl, ('axe',))})")
                return

            subs = _items(top.SubAxes)
            if not subs:
                subs = [top]

            if titles:
                if len(subs) == len(titles):
                    for sub, t in zip(subs, titles):
                        try:
                            sub.Label = t
                        except Exception as e:
                            self._once("post_label",
                                       f"[post] could not set axis label: {e}\n"
                                       f"        axis members with 'label': {self._members(sub, ('label',))}")
                            break
                else:
                    self._once("post_cnt", f"[post] Top axis has {len(subs)} sub-axes but the banner has "
                                           f"{len(titles)} groups; over-titles not applied")

            if self.hide_names:
                for sub in subs:
                    for el in _items(sub.Elements):
                        try:
                            nm, lb = _norm(el.Name), _norm(el.Label)
                        except Exception:
                            continue
                        if nm in self.hide_names or lb in self.hide_names:
                            try:
                                el.IsHidden = True
                            except Exception as e:
                                self._once("post_hide",
                                           f"[post] could not hide '{el.Name}': {e}\n"
                                           f"        element members with 'hid': {self._members(el, ('hid', 'visible'))}")
        except Exception as e:
            self._once("post_err", f"[post] post-processing failed: {e}")

    def _build_all(self, doc, jobs, bexpr, titles, quiet=False):
        """Create every job in doc. Returns (created, failed[(name, error)])."""
        created, failed, total = 0, [], len(jobs)
        for n, (name, kind, payload, title) in enumerate(jobs, start=1):
            try:
                if kind == "grid":
                    tbl, gnote = self._add_grid_table(doc, name, payload[0], payload[1], title)
                    note, with_banner = "grid table" + (f", {gnote}" if gnote else ""), False
                else:
                    tbl, note = self._add(doc, name, payload, bexpr, title)
                    with_banner = bool(bexpr)
                created += 1
                if not quiet:
                    self.log.emit(f"[ OK ] {name}  ->  {title}" + (f"   ({note})" if note else ""))
                self._apply_weight(tbl)
                if with_banner:
                    self._post(tbl, titles)
            except Exception as e:
                failed.append((name, _msg(e)))
                if not quiet:
                    self.log.emit(f"[SKIP] {name}: {_msg(e)}")
            self.progress.emit(n, total)
        return created, failed

    def run(self):
        try:
            import pythoncom
        except ImportError:
            self.done.emit(False, "pywin32 is not installed (pip install pywin32).")
            return

        pythoncom.CoInitialize()
        try:
            self.log.emit("Creating TOM document...")
            doc = self._make_doc()
            self._open_data(doc)

            if self.weight_mode == "weighted":
                self._wvar = self.weight_var or self._detect_weight()
                if not self._wvar:
                    self.done.emit(False, "Weighted mode needs a weight variable. None was found in the MDD - "
                                          "type its name in 'Applied weights'.")
                    return
                self.log.emit(f"[weight] all tables weighted by '{self._wvar}'")
            elif self.weight_mode == "unweighted":
                self.log.emit("[weight] all tables unweighted")

            items = self.items
            if self.skip_vars:
                before = len(items)
                items = [it for it in items if it[0].lower() not in self.skip_vars]
                if len(items) != before:
                    self.log.emit(f"[info] Skipped {before - len(items)} banner variable row(s)")

            chosen = ("toplines", "", [])
            if self.banner_variants:
                chosen = self._pick_variant(doc, self.banner_variants)
                if chosen is None:
                    self.done.emit(False, "TOM rejected every banner expression - see the [banner] lines in the log.")
                    return
            _label, bexpr, titles = chosen

            jobs = self._build_jobs(items)
            created, failed = self._build_all(doc, jobs, bexpr, titles)


            doc.Save(self.out_path)
            self.log.emit(f"\nSaved {created} table(s) -> {self.out_path}")
            if failed:
                self.log.emit(f"{len(failed)} variable(s) failed:")
                for v, err in failed:
                    self.log.emit(f"   - {v}: {err}")

            msg = f"{created} table(s) created"
            if failed:
                msg += f", {len(failed)} failed"
            self.done.emit(created > 0, msg)
        except Exception as e:
            self.log.emit(traceback.format_exc())
            self.done.emit(False, str(e))
        finally:
            try:
                if self._cn is not None:
                    self._cn.Close()
            except Exception:
                pass
            pythoncom.CoUninitialize()


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1150, 840)
        self.items = []
        self.banner_variants = []
        self.banner_vars = set()
        self.worker = None

        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(20, 18, 20, 18)
        outer.setSpacing(14)

        title = QLabel(APP_TITLE)
        title.setObjectName("title")
        sub = QLabel("Generate IBM SPSS Dimensions .mtd table files from an Excel table list and banner spec")
        sub.setObjectName("subtitle")
        outer.addWidget(title)
        outer.addWidget(sub)

        outer.addWidget(self._build_inputs_card())

        splitter = QSplitter(Qt.Vertical)
        splitter.addWidget(self._build_preview_card())
        splitter.addWidget(self._build_log_card())
        splitter.setSizes([340, 200])
        splitter.setChildrenCollapsible(False)
        outer.addWidget(splitter, 1)

        bottom = QHBoxLayout()
        self.progress = QProgressBar()
        self.progress.setValue(0)
        self.status = QLabel("Ready")
        self.status.setObjectName("subtitle")
        self.btn_generate = QPushButton("Generate MTD")
        self.btn_generate.setObjectName("primary")
        self.btn_generate.clicked.connect(self.on_generate)
        bottom.addWidget(self.status, 0)
        bottom.addWidget(self.progress, 1)
        bottom.addWidget(self.btn_generate, 0)
        outer.addLayout(bottom)

        # all widgets exist now, so it is safe to apply the initial banner-source state
        self.on_banner_source_changed(self.cb_banner.currentText())

    # -- builders ----------------------------------------------------------
    def _card(self):
        f = QFrame()
        f.setObjectName("card")
        return f

    def _section(self, text):
        l = QLabel(text.upper())
        l.setObjectName("section")
        return l

    def _field(self, text):
        l = QLabel(text)
        l.setObjectName("field")
        return l

    def _build_inputs_card(self):
        card = self._card()
        g = QGridLayout(card)
        g.setContentsMargins(16, 14, 16, 14)
        g.setHorizontalSpacing(10)
        g.setVerticalSpacing(10)
        g.setColumnStretch(1, 1)

        g.addWidget(self._section("Inputs"), 0, 0, 1, 3)

        self.ed_mdd = QLineEdit()
        self.ed_mdd.setPlaceholderText("Select the .mdd metadata file")
        self.ed_ddf = QLineEdit()
        self.ed_ddf.setPlaceholderText("Optional .ddf case data (blank = MDD default datasource)")
        self.ed_xlsx = QLineEdit()
        self.ed_xlsx.setPlaceholderText("Excel file with the table list and banner")
        self.ed_out = QLineEdit()
        self.ed_out.setPlaceholderText("Output .mtd path")

        rows = [
            ("MDD file", self.ed_mdd, self.pick_mdd),
            ("DDF file", self.ed_ddf, self.pick_ddf),
            ("Spec (Excel)", self.ed_xlsx, self.pick_xlsx),
            ("Output MTD", self.ed_out, self.pick_out),
        ]
        r = 1
        for label, edit, handler in rows:
            btn = QPushButton("Browse")
            btn.clicked.connect(handler)
            g.addWidget(self._field(label), r, 0)
            g.addWidget(edit, r, 1)
            g.addWidget(btn, r, 2)
            r += 1

        # row: table sheet + load
        o1 = QHBoxLayout()
        o1.setSpacing(12)
        self.cb_sheet = QComboBox()
        self.cb_sheet.setMinimumWidth(170)
        self.cb_sheet.currentTextChanged.connect(lambda _t: self.load_preview(silent=True))
        self.chk_skip = QCheckBox("Skip banner variables as table rows")
        self.chk_skip.setChecked(False)
        self.chk_grid = QCheckBox("Expand grid / loop variables")
        self.chk_grid.setChecked(True)
        self.chk_grid.setToolTip("Loop[..].Child  ->  grid table (iterations x child), then one table per "
                                 "iteration against the banner")
        self.btn_preview = QPushButton("Reload spec")
        self.btn_preview.clicked.connect(self.reload_all)
        o1.addWidget(self._field("Tables sheet"))
        o1.addWidget(self.cb_sheet)
        o1.addSpacing(12)
        o1.addWidget(self.chk_skip)
        o1.addWidget(self.chk_grid)
        o1.addStretch(1)
        o1.addWidget(self.btn_preview)
        g.addLayout(o1, r, 0, 1, 3)
        r += 1

        # row: banner
        o2 = QHBoxLayout()
        o2.setSpacing(12)
        self.cb_banner = QComboBox()
        self.cb_banner.setMinimumWidth(170)
        self.cb_banner.addItem(NO_BANNER)
        self.cb_banner.currentTextChanged.connect(self.on_banner_source_changed)
        self.ed_hide = QLineEdit("Base, Unweighted Base")
        self.ed_hide.setPlaceholderText("Comma-separated element names or labels")
        self.ed_hide.setToolTip("Elements with these names/labels are hidden in the Top (banner) axis")
        self.chk_codes = QCheckBox("Wrap category names: Sex = _1  \u2192  Sex = {_1}")
        self.chk_codes.setChecked(True)
        self.chk_codes.setToolTip("Needed for categorical variables. Numeric comparisons such as Age >= 18 are never changed")
        self.chk_codes.toggled.connect(lambda _c: self.load_banner(silent=True))
        o2.addWidget(self._field("Banner source"))
        o2.addWidget(self.cb_banner)
        o2.addSpacing(12)
        o2.addWidget(self.chk_codes)
        o2.addStretch(1)
        g.addLayout(o2, r, 0, 1, 3)
        r += 1

        # row: hide elements (below Banner source)
        g.addWidget(self._field("Hide in top axis"), r, 0)
        g.addWidget(self.ed_hide, r, 1, 1, 2)
        r += 1

        # row: applied weights
        self.cb_weight = QComboBox()
        self.cb_weight.addItems(["As defined (no change)", "Weighted", "Unweighted only"])
        self.cb_weight.setMinimumWidth(200)
        self.ed_wvar = QLineEdit()
        self.ed_wvar.setPlaceholderText("Weight variable (blank = auto-detect)")
        self.ed_wvar.setEnabled(False)
        self.cb_weight.currentIndexChanged.connect(lambda i: self.ed_wvar.setEnabled(i == 1))
        wl = QHBoxLayout()
        wl.setSpacing(12)
        wl.addWidget(self.cb_weight)
        wl.addWidget(self.ed_wvar, 1)
        g.addWidget(self._field("Applied weights"), r, 0)
        g.addLayout(wl, r, 1, 1, 2)
        return card

    def _make_table(self, headers, modes):
        t = QTableWidget(0, len(headers))
        t.setHorizontalHeaderLabels(headers)
        t.setAlternatingRowColors(True)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        t.setSelectionBehavior(QTableWidget.SelectRows)
        t.verticalHeader().setVisible(False)
        hh = t.horizontalHeader()
        for i, m in enumerate(modes):
            hh.setSectionResizeMode(i, m)
        return t

    def _build_preview_card(self):
        card = self._card()
        v = QVBoxLayout(card)
        v.setContentsMargins(16, 14, 16, 14)
        v.addWidget(self._section("Spec preview"))

        self.tabs = QTabWidget()
        RTC, STR = QHeaderView.ResizeToContents, QHeaderView.Stretch
        self.table = self._make_table(["#", "Variable", "Table title"], [RTC, RTC, STR])
        self.btable = self._make_table(
            ["Group (over title)", "Sub break text", "Definition (Excel)", "Expression (TOM)"],
            [RTC, RTC, STR, STR])
        self.tabs.addTab(self.table, "Tables")
        self.tabs.addTab(self.btable, "Banner")
        v.addWidget(self.tabs)
        return card

    def _build_log_card(self):
        card = self._card()
        v = QVBoxLayout(card)
        v.setContentsMargins(16, 14, 16, 14)
        head = QHBoxLayout()
        head.addWidget(self._section("Log"))
        head.addStretch(1)
        btn_clear = QPushButton("Clear")
        btn_clear.clicked.connect(lambda: self.log_box.clear())
        head.addWidget(btn_clear)
        v.addLayout(head)
        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        v.addWidget(self.log_box)
        return card

    # -- pickers -----------------------------------------------------------
    def _start_dir(self, *edits):
        for e in edits:
            p = e.text().strip()
            if p:
                d = os.path.dirname(p)
                if os.path.isdir(d):
                    return d
        return ""

    def pick_mdd(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Select MDD", self._start_dir(self.ed_mdd), "MDD files (*.mdd);;All files (*.*)")
        if not p:
            return
        self.ed_mdd.setText(os.path.normpath(p))
        base = os.path.splitext(p)[0]
        if not self.ed_ddf.text().strip() and os.path.exists(base + ".ddf"):
            self.ed_ddf.setText(os.path.normpath(base + ".ddf"))
        self.ed_out.setText(os.path.normpath(base + ".mtd"))          # same name as the MDD

    def pick_ddf(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Select DDF", self._start_dir(self.ed_ddf, self.ed_mdd),
            "DDF files (*.ddf);;All files (*.*)")
        if p:
            self.ed_ddf.setText(os.path.normpath(p))

    def pick_xlsx(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Select spec workbook", self._start_dir(self.ed_xlsx, self.ed_mdd),
            "Excel files (*.xlsx *.xlsm);;All files (*.*)")
        if not p:
            return
        self.ed_xlsx.setText(os.path.normpath(p))
        self.populate_sheets()
        self.reload_all()

    def pick_out(self):
        p, _ = QFileDialog.getSaveFileName(
            self, "Save MTD as", self._start_dir(self.ed_out, self.ed_mdd) or "",
            "MTD files (*.mtd)")
        if p:
            if not p.lower().endswith(".mtd"):
                p += ".mtd"
            self.ed_out.setText(os.path.normpath(p))

    # -- excel preview -----------------------------------------------------
    def populate_sheets(self):
        path = self.ed_xlsx.text().strip()
        if not os.path.isfile(path):
            return
        try:
            wb = load_workbook(path, read_only=True)
            names = wb.sheetnames
            wb.close()
        except Exception as e:
            self.append_log(f"[ERROR] Cannot open Excel file: {e}")
            return

        self.cb_sheet.blockSignals(True)
        self.cb_banner.blockSignals(True)
        self.cb_sheet.clear()
        self.cb_sheet.addItems(names)
        if "Tables" in names:
            self.cb_sheet.setCurrentText("Tables")
        self.cb_banner.clear()
        self.cb_banner.addItem(NO_BANNER)
        self.cb_banner.addItems(names)
        for n in names:
            if "banner" in n.lower():
                self.cb_banner.setCurrentText(n)
                break
        self.cb_sheet.blockSignals(False)
        self.cb_banner.blockSignals(False)
        self.on_banner_source_changed(self.cb_banner.currentText())

    def _fill(self, table, rows, center_first=False):
        table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            for c, text in enumerate(row):
                it = QTableWidgetItem(str(text))
                if center_first and c == 0:
                    it.setTextAlignment(Qt.AlignCenter)
                table.setItem(r, c, it)

    def load_preview(self, silent=False):
        path = self.ed_xlsx.text().strip()
        if not os.path.isfile(path):
            if not silent:
                QMessageBox.warning(self, APP_TITLE, "Select a valid Excel file first.")
            return False
        if self.cb_sheet.count() == 0:
            self.populate_sheets()
        sheet = self.cb_sheet.currentText()
        try:
            self.items = read_table_list(path, sheet)
        except Exception as e:
            self.items = []
            self.table.setRowCount(0)
            self.tabs.setTabText(0, "Tables")
            if not silent:
                QMessageBox.critical(self, APP_TITLE, str(e))
            self.append_log(f"[ERROR] {e}")
            return False

        self._fill(self.table, [(i + 1, v, t) for i, (v, t) in enumerate(self.items)], True)
        self.tabs.setTabText(0, f"Tables ({len(self.items)})")
        self.append_log(f"Loaded {len(self.items)} variables from sheet '{sheet}'")
        return True

    def on_banner_source_changed(self, text):
        none = text == NO_BANNER
        self.chk_codes.setEnabled(not none)
        if none:
            self.banner_variants, self.banner_vars = [], set()
            self.btable.setRowCount(0)
            self.tabs.setTabText(1, "Banner")
        else:
            self.load_banner(silent=True)

    def load_banner(self, silent=False):
        sheet = self.cb_banner.currentText()
        if sheet == NO_BANNER:
            return True
        path = self.ed_xlsx.text().strip()
        if not os.path.isfile(path):
            if not silent:
                QMessageBox.warning(self, APP_TITLE, "Select a valid Excel file first.")
            return False
        try:
            has_total, total_defn, groups = read_banner(path, sheet, FIRST_ROW)
            variants, preview, anchors = build_banner(has_total, total_defn, groups, self.chk_codes.isChecked())
            if not variants:
                raise ValueError(
                    f"No banner definitions found in '{sheet}'. "
                    f"Expected: col A over title, col B sub break text, col C definition (data from row {FIRST_ROW}).")
        except Exception as e:
            self.banner_variants, self.banner_vars = [], set()
            self.btable.setRowCount(0)
            self.tabs.setTabText(1, "Banner")
            if not silent:
                QMessageBox.critical(self, APP_TITLE, str(e))
            self.append_log(f"[ERROR] {e}")
            return False

        self.banner_variants, self.banner_vars = variants, anchors
        self._fill(self.btable, preview)
        self.tabs.setTabText(1, f"Banner ({len(groups)} groups, {len(preview)} columns)")
        self.append_log(f"Loaded banner '{sheet}': {len(groups)} groups, {len(preview)} columns"
                        + ("" if has_total else "  [info] no Total row detected"))
        return True

    def reload_all(self):
        self.load_preview(silent=False)
        self.load_banner(silent=False)

    # -- generate ----------------------------------------------------------
    def append_log(self, text):
        self.log_box.appendPlainText(text)
        sb = self.log_box.verticalScrollBar()
        sb.setValue(sb.maximum())

    def on_generate(self):
        mdd = self.ed_mdd.text().strip()
        ddf = self.ed_ddf.text().strip() or None
        out = self.ed_out.text().strip()

        if not os.path.isfile(mdd):
            QMessageBox.warning(self, APP_TITLE, "Select a valid MDD file.")
            return
        if ddf and not os.path.isfile(ddf):
            QMessageBox.warning(self, APP_TITLE, "The DDF file does not exist.")
            return
        if not out:
            out = os.path.splitext(mdd)[0] + ".mtd"                         # default: same name as the MDD
            self.ed_out.setText(os.path.normpath(out))
        if not self.load_preview(silent=False) or not self.items:
            return

        if self.cb_banner.currentText() == NO_BANNER:
            banner_variants, banner_vars = [], set()
        else:
            if not self.load_banner(silent=False):
                return
            banner_variants, banner_vars = self.banner_variants, self.banner_vars

        if os.path.exists(out):
            ans = QMessageBox.question(
                self, APP_TITLE, f"'{os.path.basename(out)}' already exists. Overwrite?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ans != QMessageBox.Yes:
                return

        self.btn_generate.setEnabled(False)
        self.progress.setValue(0)
        self.status.setText("Working...")
        self.append_log("-" * 60)

        skip = banner_vars if self.chk_skip.isChecked() else set()
        hide = {_norm(x) for x in self.ed_hide.text().split(",") if x.strip()}
        wmode = ["as_is", "weighted", "unweighted"][self.cb_weight.currentIndex()]
        self.worker = BuildWorker(mdd, ddf, list(self.items), banner_variants, out, skip, hide,
                                  self.chk_grid.isChecked(), wmode, self.ed_wvar.text().strip(), self)
        self.worker.log.connect(self.append_log)
        self.worker.progress.connect(self.on_progress)
        self.worker.done.connect(self.on_done)
        self.worker.start()

    def on_progress(self, i, total):
        self.progress.setMaximum(max(total, 1))
        self.progress.setValue(i)

    def on_done(self, ok, msg):
        self.btn_generate.setEnabled(True)
        self.status.setText("Done" if ok else "Failed")
        if ok:
            if "failed" in msg:
                msg += "\n\nSee the log for the tables that failed."
            QMessageBox.information(self, APP_TITLE, msg)
        else:
            QMessageBox.critical(self, APP_TITLE, f"Generation failed:\n{msg}")


def resource_path(name):
    """Path to a bundled file - works from source and from a PyInstaller build."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def main():
    # own taskbar identity so Windows shows our icon instead of python.exe's
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Joemar.MTDTableGenerator")
    except Exception:
        pass

    app = QApplication(sys.argv)
    icon_file = resource_path("TABLE_MTD.ico")
    if os.path.exists(icon_file):
        app.setWindowIcon(QIcon(icon_file))
    app.setStyle("Fusion")
    app.setFont(QFont("Segoe UI", 10))
    app.setStyleSheet(DARK_QSS)
    w = MainWindow()
    w.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()