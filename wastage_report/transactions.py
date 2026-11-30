"""
Transaction Report parser (.xlsb or .xlsx export, header row located by content).

Per (item, date) it accumulates six quantities:
  0 consumption  PROCESS  / STOCKOUT
  1 floor        WASTAGE  / STOCKOUT, From Warehouse not a PM store
  2 store        WASTAGE  / STOCKOUT, From Warehouse in WH-PM-MDKCBE / WH-PM-MDKCBE2
  3 writeoff     WRITEOFF / STOCKOUT
  4 by-product   PROCESS  / STOCKOUT flagged "Is By Product Consumption" = Y   (used for blends)
  5 reclaimed    PROCESS  / STOCKIN  on work centre RECLAIM                     (used for blends)

Only the STOCKOUT leg is used for wastage/writeoff: each of those transactions also has a
paired STOCKIN leg into the wastage/writeoff warehouse, counting it would double the figures.
"""
import collections
from datetime import date, datetime, timedelta

from .utils import norm_disp

STORE_WAREHOUSES = {"WH-PM-MDKCBE", "WH-PM-MDKCBE2"}
CONS, FLOOR, STORE, WRITEOFF, BYPROD, RECLAIM = range(6)
REQUIRED = ("Transaction Type", "Movement Type", "Doc_Date", "Qty")      # plus Item_Name and/or Item Id


def _rows_xlsb(path):
    import pyxlsb
    with pyxlsb.open_workbook(path) as wb:
        with wb.get_sheet(wb.sheets[0]) as sh:
            it = sh.rows()
            head = None
            for row in it:
                vals = [c.v for c in row]
                if all(h in vals for h in REQUIRED) and ("Item_Name" in vals or "Item Id" in vals):
                    head = {str(x).strip(): i for i, x in enumerate(vals) if x}
                    break
            if head is None:
                raise ValueError(f"{path}: Transaction Report header row not found")
            for row in it:
                vals = [c.v for c in row]
                g = {k: (vals[i] if i < len(vals) else None) for k, i in head.items()}
                d = g.get("Doc_Date")
                g["Doc_Date"] = date(1899, 12, 30) + timedelta(days=int(d)) if isinstance(d, (int, float)) else None
                yield g


def _rows_xlsx(path):
    import openpyxl
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = None
    for r in it:
        if r and all(h in r for h in REQUIRED) and ("Item_Name" in r or "Item Id" in r):
            head = {str(x).strip(): i for i, x in enumerate(r) if x}
            break
    if head is None:
        raise ValueError(f"{path}: Transaction Report header row not found")
    for r in it:
        if not r:
            continue
        g = {k: (r[i] if i < len(r) else None) for k, i in head.items()}
        d = g.get("Doc_Date")
        g["Doc_Date"] = d.date() if isinstance(d, datetime) else d
        yield g


def read_rows(path):
    return _rows_xlsb(path) if str(path).lower().endswith(".xlsb") else _rows_xlsx(path)


def _item_id(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


def parse(paths, id_names=None):
    """
    Returns (daily, meta, id_names): daily[(item, date)] = [6 floats]; meta[item] = (uom, item_type);
    id_names maps Item Id -> Item Name. Some exports carry only 'Item Id' (no 'Item_Name'): their
    names are looked up in id_names, which is filled from every file that has both columns
    (files with names are read first). Rows whose Item Id cannot be named are counted in
    id_names['__unresolved__'].
    """
    daily = collections.defaultdict(lambda: [0.0] * 6)
    meta = {}
    id_names = {} if id_names is None else id_names
    unresolved = id_names.setdefault("__unresolved__", collections.Counter())
    deferred = []
    for p in list(paths) + [None]:
        if p is None:
            todo, deferred = deferred, []
        else:
            todo = [p]
        for path in todo:
            rows = read_rows(path)
            first = next(rows, None)
            if first is None:
                continue
            if "Item_Name" not in first and p is not None:
                deferred.append(path)                      # name-less export: read after the others
                continue
            for g in _chain(first, rows):
                _add(g, daily, meta, id_names, unresolved)
    return dict(daily), meta, id_names


def _chain(first, rows):
    yield first
    yield from rows


def _add(g, daily, meta, id_names, unresolved):
    tt = str(g.get("Transaction Type") or "").upper()
    mv = str(g.get("Movement Type") or "").upper()
    iid = _item_id(g.get("Item Id"))
    nm = norm_disp(g.get("Item_Name"))
    if nm and iid is not None:
        id_names.setdefault(iid, nm)
    elif not nm and iid is not None:
        nm = id_names.get(iid, "")
        if not nm and str(g.get("Item_Type_Name") or "").upper() not in ("PRODUCT", "BY-PRODUCT"):
            unresolved[iid] += 1                       # products are excluded from the report anyway
    d = g.get("Doc_Date")
    if not nm or not isinstance(d, date) or tt not in ("PROCESS", "WASTAGE", "WRITEOFF"):
        return
    try:
        q = float(g.get("Qty"))
    except (TypeError, ValueError):
        return
    meta.setdefault(nm, (g.get("UOM_Name") or "", str(g.get("Item_Type_Name") or "").upper()))
    a = daily[(nm, d)]
    if mv == "STOCKOUT":
        if tt == "PROCESS":
            a[CONS] += q
            if str(g.get("Is By Product Consumption") or "").upper() == "Y":
                a[BYPROD] += q
        elif tt == "WRITEOFF":
            a[WRITEOFF] += q
        elif norm_disp(g.get("From Warehouse")).upper() in STORE_WAREHOUSES:
            a[STORE] += q
        else:
            a[FLOOR] += q
    elif mv == "STOCKIN" and tt == "PROCESS" and str(g.get("Workcenter_Name") or "").upper() == "RECLAIM":
        a[RECLAIM] += q
