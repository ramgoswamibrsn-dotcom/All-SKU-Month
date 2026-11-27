"""
Traceability workbook updater
-----------------------------
Reads a monthly Weaving Production file and/or Dispatch file (any month, any
name) and adds the rows into the main SKU workbook.

Rules (as given):
  * One sheet per SKU (Fabric ID). A new SKU gets a new sheet.
  * Weaving rows go in the "Weaving Production" columns, split by Lot Group.
  * Lot Group = 4 characters of the lot no. after the year and the optional
    'G' prefix.   26GD3I7571 -> D3I7     26GE1452 -> E145    26D3E7602 -> D3E7
  * A blank row separates one Lot Group from the next.
  * Dispatch rows go in the "Dispatch Details" columns of the same SKU sheet,
    inside the Lot Group of their lot no. (no separate dispatch sheet).
  * Uploading the same file again adds nothing (no duplicates).
  * Yarn purchase / issue / warping columns are never touched here.
"""
import re
from collections import Counter, defaultdict
from copy import copy
from datetime import datetime, date

import pandas as pd
from openpyxl import load_workbook

WEAVE_FIELDS = ["date", "challan", "fabric", "design", "color", "size", "lot", "qty", "cons", "loss"]
DISP_FIELDS = ["date", "challan", "fabric", "design", "color", "size", "lot", "qty", "wt"]

# Accepted column names in uploaded files (case, spaces, symbols ignored)
ALIASES = {
    "date": ["date", "challandate", "weavingdate", "productiondate", "dispatchdate"],
    "challan": ["challanno", "challan", "challannumber", "challanno."],
    "fabric": ["fabricid", "fabricyarnid", "itemid", "item", "sku", "skuno", "skunumber"],
    "design": ["design"],
    "color": ["color", "colour"],
    "size": ["size"],
    "lot": ["lotno", "lot", "lotnumber"],
    "qty": ["qtypcs", "qty", "quantity", "pcs", "qtypieces"],
    "cons": ["consumptionfabricyarnweightkg", "consumptionkg", "consumption", "yarnconsumption"],
    "loss": ["processlosskg", "processloss", "loss"],
    "wt": ["fabricyarnweightkg", "weightkg", "weight", "fabricweightkg", "yarnweightkg"],
}


def _norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def lot_group(lot):
    """26GD3I7571 -> D3I7 ; 26D3E7602 -> D3E7"""
    s = str(lot).strip().upper()
    return s[3:7] if s[2:3] == "G" else s[2:6]


def _clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
        return None
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def _key_val(v):
    v = _clean(v)
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        return round(float(v), 3)
    return None if v is None else str(v).strip().upper()


def _row_key(row):
    # date, challan, lot, qty and the last weight column identify a row
    return tuple(_key_val(x) for x in row)


def _fabric_name(v):
    v = _clean(v)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip() if v is not None else None


def _fabric_cell(v):
    s = _fabric_name(v)
    return int(s) if s and s.isdigit() else s


# ----------------------------------------------------------------- reading input
def read_source(file, kind):
    """Read an uploaded weaving/dispatch file (xlsx/xls/csv) into row tuples.
    kind = 'weaving' or 'dispatch'. Returns (rows, notes)."""
    fields = WEAVE_FIELDS if kind == "weaving" else DISP_FIELDS
    name = getattr(file, "name", str(file)).lower()
    if name.endswith(".csv"):
        frames = [pd.read_csv(file, header=None, dtype=object)]
    else:
        frames = list(pd.read_excel(file, sheet_name=None, header=None, dtype=object).values())
    rows, notes = [], []
    for df in frames:
        hdr_idx, colmap = None, {}
        for i in range(min(15, len(df))):
            names = [_norm(x) for x in df.iloc[i].tolist()]
            cm = {}
            for f in fields:
                for j, n in enumerate(names):
                    if n in ALIASES[f] and j not in cm.values():
                        cm[f] = j
                        break
            if {"fabric", "lot"} <= set(cm):
                hdr_idx, colmap = i, cm
                break
        if hdr_idx is None:
            continue
        missing = [f for f in fields if f not in colmap]
        if missing:
            notes.append("Columns not found (left blank): " + ", ".join(missing))
        for _, r in df.iloc[hdr_idx + 1:].iterrows():
            vals = [_clean(r.iloc[colmap[f]]) if f in colmap else None for f in fields]
            d = dict(zip(fields, vals))
            if not d["fabric"] or not d["lot"]:
                continue
            if isinstance(d["date"], str):
                dt = pd.to_datetime(d["date"], dayfirst=True, errors="coerce")
                d["date"] = None if pd.isna(dt) else dt.to_pydatetime()
            d["fabric"] = _fabric_cell(d["fabric"])
            d["lot"] = str(d["lot"]).strip()
            for f in ("qty", "cons", "loss", "wt"):
                if f in d and d[f] is not None:
                    try:
                        d[f] = float(d[f])
                    except (TypeError, ValueError):
                        d[f] = None
            rows.append(tuple(d[f] for f in fields))
    if not rows:
        notes.append("No rows read: the file needs at least 'Fabric ID' and 'Lot No.' columns.")
    return rows, notes


# ----------------------------------------------------------------- sheet layout
def _blocks(ws):
    w = d = None
    for c in ws[3]:
        t = str(c.value or "")
        if "Weaving" in t:
            w = c.column
        if "Dispatch" in t:
            d = c.column
    if not (w and d):
        raise ValueError(f"Sheet {ws.title}: cannot find 'Weaving Production' / 'Dispatch Details' headings in row 3")
    return w, d


def _read_existing(ws, w, d):
    weave, disp = [], []
    for r in range(5, ws.max_row + 1):
        a = [ws.cell(r, w + i).value for i in range(len(WEAVE_FIELDS))]
        b = [ws.cell(r, d + i).value for i in range(len(DISP_FIELDS))]
        if isinstance(a[0], str) and a[0].startswith("Lot Group"):
            continue
        if a[6]:
            weave.append(tuple(a))
        if b[6]:
            disp.append(tuple(b))
    return weave, disp


def _capture_styles(ws, w, d):
    row = 6
    for r in range(5, ws.max_row + 1):
        if ws.cell(r, w + 6).value and not str(ws.cell(r, w).value or "").startswith("Lot Group"):
            row = r
            break
    heading = None
    for r in range(5, ws.max_row + 1):
        if str(ws.cell(r, w).value or "").startswith("Lot Group"):
            heading = copy(ws.cell(r, w)._style)
            break
    cols = {c: copy(ws.cell(row, c)._style) for c in range(w, d + len(DISP_FIELDS))}
    return heading, cols


def _clear(ws, first_col, last_col):
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= 5 and mr.min_col >= first_col and mr.max_col <= last_col:
            ws.unmerge_cells(str(mr))
    for r in range(5, ws.max_row + 1):
        for c in range(first_col, last_col + 1):
            ws.cell(r, c).value = None


def _merge_counts(existing, new):
    """Union that keeps genuine repeats but never doubles a re-uploaded row."""
    e, n = defaultdict(list), defaultdict(list)
    for r in existing:
        e[_row_key(r)].append(r)
    for r in new:
        n[_row_key(r)].append(r)
    out, added = [], 0
    for k in set(e) | set(n):
        base = e.get(k, [])
        extra = n.get(k, [])
        take = max(len(base), len(extra))
        rows = list(base) + list(extra)[len(base):take]
        added += max(0, take - len(base))
        out.extend(rows)
    return out, added


def _sort_key(row):
    dt = row[0]
    if isinstance(dt, str):
        dt = None
    return (dt or datetime.max, str(row[1] or ""))


def _write(ws, w, d, weave, disp, styles):
    heading_style, col_styles = styles
    first_col, last_col = w, d + len(DISP_FIELDS) - 1
    _clear(ws, w, d + len(DISP_FIELDS) - 1)
    groups = defaultdict(lambda: ([], []))
    for r in weave:
        groups[lot_group(r[6])][0].append(r)
    for r in disp:
        groups[lot_group(r[6])][1].append(r)
    row = 5
    for gi, g in enumerate(sorted(groups)):
        wr, dr = sorted(groups[g][0], key=_sort_key), sorted(groups[g][1], key=_sort_key)
        h = ws.cell(row, w, f"Lot Group: {g}")
        if heading_style is not None:
            h._style = copy(heading_style)
        ws.merge_cells(start_row=row, start_column=w, end_row=row, end_column=w + len(WEAVE_FIELDS) - 1)
        row += 1
        for i in range(max(len(wr), len(dr))):
            for k, rec in ((w, wr[i] if i < len(wr) else None), (d, dr[i] if i < len(dr) else None)):
                if rec is None:
                    continue
                for j, v in enumerate(rec):
                    c = ws.cell(row, k + j, v)
                    if (k + j) in col_styles:
                        c._style = copy(col_styles[k + j])
            row += 1
        row += 1  # blank row between lot groups
    return len(groups)


# ----------------------------------------------------------------- main entry
def update_workbook(main_path, out_path, weaving=None, dispatch=None):
    """weaving / dispatch = list of file objects/paths (monthly files).
    Returns a report dict."""
    wb = load_workbook(main_path)
    report = {"weaving_read": 0, "dispatch_read": 0, "weaving_added": 0, "dispatch_added": 0,
              "new_sheets": [], "per_sheet": {}, "notes": []}
    incoming = {"weaving": defaultdict(list), "dispatch": defaultdict(list)}
    for kind, files in (("weaving", weaving or []), ("dispatch", dispatch or [])):
        fields = WEAVE_FIELDS if kind == "weaving" else DISP_FIELDS
        for f in files:
            rows, notes = read_source(f, kind)
            report["notes"] += [f"{getattr(f, 'name', f)}: {n}" for n in notes]
            report[f"{kind}_read"] += len(rows)
            for r in rows:
                incoming[kind][_fabric_name(r[fields.index('fabric')])].append(r)

    skus = sorted(set(incoming["weaving"]) | set(incoming["dispatch"]), key=str)
    template = next((ws for ws in wb.worksheets if ws.max_row >= 6), wb.worksheets[0])
    t_styles = _capture_styles(template, *_blocks(template))
    t_layout = _blocks(template)

    for sku in skus:
        if sku not in wb.sheetnames:
            new = wb.copy_worksheet(template)
            new.title = sku[:31]
            w, d = t_layout
            _clear(new, 1, new.max_column)
            for r in range(5, new.max_row + 1):
                for c in range(1, new.max_column + 1):
                    new.cell(r, c).value = None
            ws, styles = new, t_styles
            report["new_sheets"].append(sku)
        else:
            ws = wb[sku]
            styles = None
        w, d = _blocks(ws)
        if styles is None:
            styles = _capture_styles(ws, w, d)
        ex_w, ex_d = _read_existing(ws, w, d)
        all_w, add_w = _merge_counts(ex_w, incoming["weaving"].get(sku, []))
        all_d, add_d = _merge_counts(ex_d, incoming["dispatch"].get(sku, []))
        n = _write(ws, w, d, all_w, all_d, styles)
        report["weaving_added"] += add_w
        report["dispatch_added"] += add_d
        report["per_sheet"][sku] = {"weaving_added": add_w, "dispatch_added": add_d, "lot_groups": n}

    wb.save(out_path)
    return report


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description="Add monthly weaving / dispatch files into the traceability workbook")
    p.add_argument("main")
    p.add_argument("-w", "--weaving", nargs="*", default=[])
    p.add_argument("-d", "--dispatch", nargs="*", default=[])
    p.add_argument("-o", "--out", default="updated_traceability.xlsx")
    a = p.parse_args()
    rep = update_workbook(a.main, a.out, a.weaving, a.dispatch)
    print(rep)
  
