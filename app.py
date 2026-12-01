"""
Purchase Reconciliation — backend.

Reconciles broker order exports (TickPick ACH / GoTickets orders) against the
TicketVault Purchase Details exports, by order number, verifying amounts match
within a tolerance.

Per-file selections come from the UI:
  * each Purchase Details file has a Platform dropdown (TickPick / GoTickets)
  * each Broker Order file has a Platform dropdown AND a Broker dropdown
    (broker = a Short Name from the Master Mapping List)

Output workbook tabs: Summary, Exceptions, Matched.
"""

import io
import os
import csv
import re
import time
import uuid
import tempfile
import datetime as dt
from collections import defaultdict

from flask import Flask, request, jsonify, send_file, send_from_directory, abort
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

app = Flask(__name__, static_folder=None)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STORE_DIR = os.path.join(tempfile.gettempdir(), "recon_store")
os.makedirs(STORE_DIR, exist_ok=True)

DEFAULT_TOLERANCE = 0.05
MAPPING_FILE = os.path.join(BASE_DIR, "Master_Mapping_List.xlsx")
EXCLUDE_BROKERS = {"needle", "damona"}

# --------------------------------------------------------------------------- #
# Broker short-name list (from the Master Mapping List, col "Short Name")
# --------------------------------------------------------------------------- #

def load_broker_short_names():
    names = []
    try:
        wb = load_workbook(MAPPING_FILE, data_only=True, read_only=True)
        ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        header = [str(c or "").strip().lower() for c in rows[0]]
        try:
            ci = header.index("short name")
        except ValueError:
            ci = 1
        seen = set()
        for r in rows[1:]:
            v = (str(r[ci]).strip() if ci < len(r) and r[ci] else "")
            if v and v.lower() not in EXCLUDE_BROKERS and v not in seen:
                seen.add(v)
                names.append(v)
    except Exception:
        names = ["Asher", "Chase", "GK", "Grossman", "Katz", "Levine", "Levovitz",
                 "Pollak", "Sternbuch", "TL", "TTG", "Waxler", "Y&S",
                 "YourTix", "YourTickets"]
    return names


BROKER_NAMES = load_broker_short_names()

# --------------------------------------------------------------------------- #
# Generic helpers
# --------------------------------------------------------------------------- #

_NUM_FORMULA = re.compile(r"-?\d+(\.\d+)?")


def _cleanup_old(max_age_seconds=12 * 3600):
    now = time.time()
    for name in os.listdir(STORE_DIR):
        path = os.path.join(STORE_DIR, name)
        try:
            if now - os.path.getmtime(path) > max_age_seconds:
                if os.path.isdir(path):
                    for f in os.listdir(path):
                        os.remove(os.path.join(path, f))
                    os.rmdir(path)
                else:
                    os.remove(path)
        except OSError:
            pass


def _amount(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s in ("", " "):
        return None
    if s.startswith("="):
        body = s[1:]
        return float(body) if _NUM_FORMULA.fullmatch(body) else None
    neg = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[^0-9.\-]", "", s)
    if s in ("", "-", "."):
        return None
    try:
        f = float(s)
        return -f if neg else f
    except ValueError:
        return None


def _rows_from_upload(filename, data):
    low = filename.lower()
    if low.endswith(".csv"):
        text = data.decode("utf-8-sig", errors="replace")
        return [list(r) for r in csv.reader(io.StringIO(text))]
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    best, best_score = None, -1
    for ws in wb.worksheets:
        score = (ws.max_row or 0) * (ws.max_column or 1)
        if score > best_score:
            best, best_score = ws, score
    rows = [list(r) for r in best.iter_rows(values_only=True)]
    wb.close()
    return rows


def _norm_header(s):
    return re.sub(r"\s+", " ", str(s or "").strip()).lower()


def _find_header_row(rows):
    for i, row in enumerate(rows[:15]):
        cells = [_norm_header(c) for c in row]
        if len([c for c in cells if c]) >= 2:
            return i, cells
    return 0, [_norm_header(c) for c in (rows[0] if rows else [])]


def _col_index(header, *names):
    wanted = [_norm_header(n) for n in names]
    for i, h in enumerate(header):
        if h in wanted:
            return i
    return None


def _detect_kind(header):
    hset = set(header)
    if "ext po #" in hset and "total cost" in hset:
        return "details"
    # TickPick ACH: original layout uses "Order Total"; alternate layout uses
    # "Amount" (with a "Type" column). Both key off "Order Number".
    if "order number" in hset and ("order total" in hset or "amount" in hset):
        return "broker_tickpick"
    if "id" in hset and "order_total" in hset:
        return "broker_gotickets"
    return "unknown"


# --------------------------------------------------------------------------- #
# Parsing
# --------------------------------------------------------------------------- #

def parse_details(rows, platform):
    """Parse a Purchase Details export. Platform comes from the UI dropdown.
    Returns {(platform, ext_po): {amount, lines}}."""
    hidx, header = _find_header_row(rows)
    ci_ext = _col_index(header, "Ext PO #")
    ci_tc = _col_index(header, "Total Cost")
    if ci_ext is None or ci_tc is None:
        raise ValueError("Purchase Details file is missing 'Ext PO #' or 'Total Cost'.")
    out = {}
    for row in rows[hidx + 1:]:
        ext = str(row[ci_ext] if ci_ext < len(row) else "" or "").strip()
        if not ext:
            continue
        amt = _amount(row[ci_tc] if ci_tc < len(row) else None) or 0.0
        key = (platform, ext)
        rec = out.get(key)
        if rec is None:
            out[key] = {"amount": amt, "lines": 1}
        else:
            rec["amount"] += amt
            rec["lines"] += 1
    return out


REFUND_TYPES = ("refund", "credit", "reversal", "chargeback", "charge back",
                "return", "void", "cancel")


def parse_broker(rows, filename, kind, broker, platform):
    """Parse a broker order export. broker + platform come from the UI.

    TickPick has two layouts:
      * original  — "Order Number" + "Order Total" (refunds are negative totals)
      * alternate — "Order Number" + "Amount", with a "Type" column. A refund-like
        Type (Refund/Credit/Reversal/…) forces the amount negative so the refund /
        cancellation exclusion treats it the same as a negative Order Total.
    """
    hidx, header = _find_header_row(rows)
    ci_type = ci_status = None
    if kind == "broker_tickpick":
        ci_ord = _col_index(header, "Order Number")
        ci_tot = _col_index(header, "Order Total", "Amount")
        ci_type = _col_index(header, "Type")
    else:
        ci_ord = _col_index(header, "id")
        ci_tot = _col_index(header, "order_total")
        ci_status = _col_index(header, "order_status")
    if ci_ord is None or ci_tot is None:
        raise ValueError(f"{os.path.basename(filename)}: order-number / total columns not found.")
    out = []
    for row in rows[hidx + 1:]:
        on = str(row[ci_ord] if ci_ord < len(row) else "" or "").strip()
        if not on:
            continue
        # GoTickets: skip canceled orders — they aren't expected in TicketVault.
        if ci_status is not None:
            status = str(row[ci_status] if ci_status < len(row) else "" or "").strip().lower()
            if status == "canceled" or status == "cancelled":
                continue
        total = _amount(row[ci_tot] if ci_tot < len(row) else None)
        if ci_type is not None and total is not None:
            typ = str(row[ci_type] if ci_type < len(row) else "" or "").strip().lower()
            if any(k in typ for k in REFUND_TYPES):
                total = -abs(total)
        out.append({
            "platform": platform,
            "broker": broker,
            "file": os.path.basename(filename),
            "order": on,
            "total": total,
        })
    return out


# --------------------------------------------------------------------------- #
# Reconciliation
# --------------------------------------------------------------------------- #

def filter_refunds(broker_rows, tolerance):
    """Drop refunds and fully-canceled orders before reconciliation.

    A broker row with a negative Order Total is a refund and is never expected
    in TicketVault, so it is always excluded. If, within the SAME file, that
    refund offsets the order's original purchase (the rows for that order net to
    ~$0), the original purchase line is excluded too — the order was canceled.
    A refund whose original purchase is NOT in the same file only removes the
    refund; any positive purchase lines are kept and reconciled normally.
    Returns (kept_rows, excluded_orders_set, excluded_row_count)."""
    eps = 0.005
    by_file_order = defaultdict(list)
    for r in broker_rows:
        by_file_order[(r["file"], r["order"])].append(r)

    kept, excluded_orders, excluded_rows = [], set(), 0
    for (_file, order), rows in by_file_order.items():
        has_refund = any((r["total"] or 0.0) < -eps for r in rows)
        if not has_refund:
            kept.extend(rows)
            continue
        net = sum((r["total"] or 0.0) for r in rows)
        excluded_orders.add(order)
        if abs(net) <= tolerance:
            # fully canceled: drop refund + original purchase
            excluded_rows += len(rows)
        else:
            # drop refund lines only; keep remaining positive purchase(s)
            pos = [r for r in rows if (r["total"] or 0.0) >= -eps]
            excluded_rows += len(rows) - len(pos)
            kept.extend(pos)
    return kept, excluded_orders, excluded_rows


def reconcile(broker_rows, details, tolerance):
    broker_rows, excluded_orders, excluded_rows = filter_refunds(broker_rows, tolerance)

    groups = defaultdict(lambda: {"rows": [], "net": 0.0})
    for r in broker_rows:
        g = groups[(r["platform"], r["order"])]
        g["rows"].append(r)
        g["net"] += (r["total"] or 0.0)

    matched, exceptions = [], []
    for (platform, order), g in groups.items():
        rep = g["rows"][0]
        net = round(g["net"], 2)
        n_lines = len(g["rows"])
        offsetting = n_lines > 1 and abs(net) <= tolerance

        det = details.get((platform, order))
        base = {
            "Platform": platform,
            "Broker": rep["broker"],
            "Order Number": order,
            "Platform Amount": net,
        }
        if det is None:
            exceptions.append({
                **base,
                "Issue": "Not in Purchase Details",
                "TV Amount": None,
                "Difference": None,
            })
            continue
        tv = round(det["amount"], 2)
        diff = round(tv - net, 2)
        rec = {**base, "TV Amount": tv, "Difference": diff}
        if abs(diff) <= tolerance:
            matched.append(rec)
        else:
            rec["Issue"] = "Reversed (broker nets $0)" if offsetting else "Amount mismatch"
            exceptions.append(rec)

    # per (platform, broker) rollup for the Summary
    roll = defaultdict(lambda: {"orders": set(), "matched": 0, "exceptions": 0})
    for r in broker_rows:
        roll[(r["platform"], r["broker"])]["orders"].add(r["order"])
    for m in matched:
        roll[(m["Platform"], m["Broker"])]["matched"] += 1
    for e in exceptions:
        roll[(e["Platform"], e["Broker"])]["exceptions"] += 1

    stats = []
    for (plat, brk), v in roll.items():
        stats.append({"Platform": plat, "Broker": brk, "Orders": len(v["orders"]),
                      "Matched": v["matched"], "Exceptions": v["exceptions"]})
    stats.sort(key=lambda x: (x["Platform"], x["Broker"]))

    matched.sort(key=lambda x: (x["Platform"], x["Broker"], x["Order Number"]))
    exceptions.sort(key=lambda x: (x["Issue"], x["Platform"], x["Broker"], x["Order Number"]))
    return matched, exceptions, stats, len(excluded_orders), excluded_rows


# --------------------------------------------------------------------------- #
# Workbook
# --------------------------------------------------------------------------- #

CUR = '$#,##0.00;-$#,##0.00'
HDR_FILL = PatternFill("solid", fgColor="5B9BD5")
BAND_FILL = PatternFill("solid", fgColor="DDEBF7")
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
ARIAL = "Arial"


def _autofit(ws, columns, start_row=2):
    for ci, col in enumerate(columns, start=1):
        maxlen = len(str(col)) + 3
        for r in range(start_row, ws.max_row + 1):
            v = ws.cell(r, ci).value
            if v is None:
                continue
            if isinstance(v, (int, float)):
                nf = ws.cell(r, ci).number_format or ""
                ln = len(f"{abs(v):,.2f}") + (2 if "$" in nf else 0) + (1 if v < 0 else 0)
            else:
                ln = len(str(v))
            maxlen = max(maxlen, ln)
        ws.column_dimensions[get_column_letter(ci)].width = min(max(maxlen + 2, 8), 70)


def _emit_table(wb, title, columns, rows, *, money_cols=(), left_cols=()):
    ws = wb.create_sheet(title)
    ws.append(list(columns))
    for c in range(1, len(columns) + 1):
        cell = ws.cell(1, c)
        cell.font = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
        cell.fill = HDR_FILL
        cell.alignment = CENTER
    ws.row_dimensions[1].height = 18
    for n, row in enumerate(rows):
        ws.append([row.get(col, "") for col in columns])
        r = ws.max_row
        band = BAND_FILL if n % 2 == 1 else None
        for c in range(1, len(columns) + 1):
            cell = ws.cell(r, c)
            cell.font = Font(name=ARIAL, size=10)
            col = columns[c - 1]
            if col in money_cols:
                cell.number_format = CUR
                cell.alignment = RIGHT
            elif col in left_cols:
                cell.alignment = LEFT
            else:
                cell.alignment = CENTER
            if band:
                cell.fill = band
    _autofit(ws, columns)
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"
    ws.freeze_panes = "A2"
    return ws


def build_workbook(broker_rows, details, tolerance):
    matched, exceptions, stats, excluded_orders, excluded_rows = reconcile(
        broker_rows, details, tolerance)
    total_orders = sum(s["Orders"] for s in stats)
    total_matched = sum(s["Matched"] for s in stats)
    total_exc = sum(s["Exceptions"] for s in stats)

    wb = Workbook()
    wb.remove(wb.active)

    # ---- Summary -------------------------------------------------------- #
    ws = wb.create_sheet("Summary")
    ws.append(["Purchase Reconciliation"]); ws["A1"].font = Font(name=ARIAL, size=14, bold=True)
    ws.append([f"Generated {dt.datetime.now():%B %d, %Y %I:%M %p}"])
    ws["A2"].font = Font(name=ARIAL, size=9, color="808080")
    ws.append([f"Amount tolerance: ${tolerance:,.2f}"])
    ws["A3"].font = Font(name=ARIAL, size=9, color="808080")
    ws.append([])

    cols = ["Platform", "Broker", "Orders", "Matched", "Exceptions"]
    # blue separator band (row 5)
    for c in range(1, len(cols) + 1):
        ws.cell(5, c).fill = HDR_FILL
    ws.row_dimensions[5].height = 8
    # header (row 6)
    ws.append(cols)
    for c in range(1, len(cols) + 1):
        cell = ws.cell(6, c)
        cell.font = Font(name=ARIAL, size=10, bold=True, color="FFFFFF")
        cell.fill = HDR_FILL
        cell.alignment = CENTER
    for n, s in enumerate(stats):
        ws.append([s[c] for c in cols])
        r = ws.max_row
        band = BAND_FILL if n % 2 == 1 else None
        for c in range(1, len(cols) + 1):
            cell = ws.cell(r, c)
            cell.font = Font(name=ARIAL, size=10)
            cell.alignment = CENTER
            if band:
                cell.fill = band
    ws.append(["", "TOTAL", total_orders, total_matched, total_exc])
    r = ws.max_row
    for c in range(1, len(cols) + 1):
        cell = ws.cell(r, c)
        cell.font = Font(name=ARIAL, size=10, bold=True)
        cell.alignment = CENTER
    _autofit(ws, cols, start_row=6)
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 12, 16)
    ws.column_dimensions["B"].width = max(ws.column_dimensions["B"].width or 10, 12)
    ws.freeze_panes = "A7"

    # ---- Exceptions ----------------------------------------------------- #
    exc_cols = ["Platform", "Broker", "Order Number", "Issue",
                "Platform Amount", "TV Amount", "Difference"]
    if not exceptions:
        _emit_table(wb, "Exceptions", ["Result"],
                    [{"Result": "No exceptions — every broker order matched Purchase Details."}],
                    left_cols=["Result"])
    else:
        _emit_table(wb, "Exceptions", exc_cols, exceptions,
                    money_cols=["Platform Amount", "TV Amount", "Difference"],
                    left_cols=["Issue"])

    # ---- Matched -------------------------------------------------------- #
    mat_cols = ["Platform", "Broker", "Order Number",
                "Platform Amount", "TV Amount", "Difference"]
    _emit_table(wb, "Matched", mat_cols, matched,
                money_cols=["Platform Amount", "TV Amount", "Difference"])

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    meta = {"total_orders": total_orders, "matched": total_matched,
            "exceptions": total_exc, "clean": total_exc == 0,
            "files": len(stats), "stats": stats,
            "excluded_orders": excluded_orders, "excluded_rows": excluded_rows}
    return bio.read(), meta


# --------------------------------------------------------------------------- #
# Routes
# --------------------------------------------------------------------------- #

@app.route("/")
def index():
    return send_from_directory(BASE_DIR, "index.html")


@app.route("/brokers")
def brokers():
    return jsonify({"brokers": BROKER_NAMES})


@app.route("/process", methods=["POST"])
def process():
    details_files = request.files.getlist("details")
    details_plat = request.form.getlist("details_platform")
    broker_files = request.files.getlist("broker")
    broker_plat = request.form.getlist("broker_platform")
    broker_name = request.form.getlist("broker_name")

    details_files = [f for f in details_files if f.filename]
    broker_files = [f for f in broker_files if f.filename]
    if not details_files:
        return jsonify({"error": "Please upload at least one Purchase Details file."}), 400
    if not broker_files:
        return jsonify({"error": "Please upload at least one broker order file."}), 400

    raw_tol = (request.form.get("tolerance") or "").strip()
    tolerance = DEFAULT_TOLERANCE
    if raw_tol:
        try:
            tolerance = abs(float(raw_tol))
        except ValueError:
            return jsonify({"error": "Tolerance must be a number (dollars)."}), 400

    warnings = []
    try:
        details = {}
        for i, f in enumerate(details_files):
            plat = (details_plat[i] if i < len(details_plat) else "").strip()
            if plat not in ("TickPick", "GoTickets"):
                return jsonify({"error": f"Select a platform for “{f.filename}”."}), 400
            rows = _rows_from_upload(f.filename, f.read())
            part = parse_details(rows, plat)
            for k, v in part.items():
                if k in details:
                    details[k]["amount"] += v["amount"]
                    details[k]["lines"] += v["lines"]
                else:
                    details[k] = v

        broker_rows = []
        for i, f in enumerate(broker_files):
            plat = (broker_plat[i] if i < len(broker_plat) else "").strip()
            brk = (broker_name[i] if i < len(broker_name) else "").strip()
            if plat not in ("TickPick", "GoTickets"):
                return jsonify({"error": f"Select a platform for “{f.filename}”."}), 400
            if not brk:
                return jsonify({"error": f"Select a broker for “{f.filename}”."}), 400
            rows = _rows_from_upload(f.filename, f.read())
            _, header = _find_header_row(rows)
            kind = _detect_kind(header)
            if kind not in ("broker_tickpick", "broker_gotickets"):
                warnings.append(f"“{f.filename}” doesn’t look like a broker order export — skipped.")
                continue
            broker_rows.extend(parse_broker(rows, f.filename, kind, brk, plat))

        if not broker_rows:
            return jsonify({"error": "No valid broker order rows found."}), 400

        broker_platforms = {r["platform"] for r in broker_rows}
        detail_platforms = {k[0] for k in details}
        for p in broker_platforms - detail_platforms:
            warnings.append(f"Broker orders for {p} were uploaded, but no {p} "
                            f"Purchase Details file was provided — all will show as exceptions.")

        data, meta = build_workbook(broker_rows, details, tolerance)
    except Exception as exc:
        return jsonify({"error": f"{type(exc).__name__}: {exc}"}), 500

    token = uuid.uuid4().hex
    fn_out = f"Reconciliation {dt.datetime.now():%Y-%m-%d}.xlsx"
    folder = os.path.join(STORE_DIR, token)
    os.makedirs(folder, exist_ok=True)
    with open(os.path.join(folder, fn_out), "wb") as fh:
        fh.write(data)
    _cleanup_old()
    meta.update({"download_url": f"/download/{token}", "filename": fn_out,
                 "warnings": warnings})
    return jsonify(meta)


@app.route("/download/<token>")
def download(token):
    folder = os.path.join(STORE_DIR, os.path.basename(token))
    if not os.path.isdir(folder):
        abort(404)
    xlsx = [f for f in os.listdir(folder) if f.lower().endswith(".xlsx")]
    if not xlsx:
        abort(404)
    pick = xlsx[0]
    return send_file(os.path.join(folder, pick),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name=pick)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)
