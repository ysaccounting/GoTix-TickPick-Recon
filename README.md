# Purchase Reconciliation

Web app: upload broker **order exports** (TickPick ACH and/or GoTickets orders) plus
the TicketVault **Purchase Details** exports (`.xlsx`, `.xlsm`, or `.csv`). Set the
platform on each file — and the broker on each order file — then download a workbook
that reconciles every broker order against Purchase Details and flags anything that
doesn't match.

## What it does

Every order in a broker file **must** be found in Purchase Details for the correct
amount. Orders that exist only in Purchase Details (not in any broker file) are ignored.

1. **Match by order number.** A broker order number is matched to the **Ext PO #** column
   in Purchase Details.
2. **Check the amount.** The broker order total (**Platform Amount**) must equal the
   **sum of Total Cost** (**TV Amount**) across all Purchase-Details rows carrying that
   Ext PO #, within a tolerance you set (default **$0.05**). `Difference = TV − Platform`.
3. **Platform-aware.** TickPick broker orders are checked only against Purchase-Details
   files marked TickPick; GoTickets only against GoTickets.

## The UI

Two drop zones, each accepting multiple files:

- **Purchase Details** — each file gets a **Platform** dropdown (TickPick / GoTickets).
- **Broker Order Files** — each file gets a **Platform** dropdown *and* a **Broker**
  dropdown. Broker choices are the **Short Name** values from `Master_Mapping_List.xlsx`
  (excluding Needle and Damona). The selected broker is the label shown in the output.

Both dropdowns pre-fill a best guess from the filename (e.g. `katz_tickpick_…` →
TickPick / Katz); change any that are wrong. Reconcile stays disabled until every file
has a platform (and every order file has a broker).

### Accepted broker layouts (auto-detected from the header)

- **TickPick** — two layouts are accepted:
  - `Order Number` + `Order Total` (refunds appear as negative totals), or
  - `Order Number` + `Amount` + `Type`, where a refund-like `Type`
    (Refund / Credit / Reversal / Chargeback / Return / Void / Cancel) marks the row
    as a refund.
- **GoTickets** — `id` + `order_total`. Rows whose `order_status` is **Canceled**
  are skipped (canceled orders aren't expected in TicketVault).

Refund rows (negative amounts, or refund-typed rows in the `Amount`/`Type` layout) are
excluded per the rules below.

## Output tabs

- **Summary** — title block, then a per-broker rollup: **Platform, Broker, Orders,
  Matched, Exceptions**, with a TOTAL row.
- **Exceptions** — one row per problem order: **Platform, Broker, Order Number, Issue,
  Platform Amount, TV Amount, Difference**. Issues are:
  - **Not in Purchase Details** — order number never appears in the matching-platform details.
  - **Amount mismatch** — found, but totals differ by more than the tolerance.
  - **Reversed (broker nets $0)** — offsetting charge/refund lines net to zero while
    Purchase Details shows a real amount.
- **Matched** — **Platform, Broker, Order Number, Platform Amount, TV Amount, Difference**.

### How edge cases are handled

- **Refunds & canceled orders are excluded.** A broker row with a **negative** order
  total is a refund and isn't expected in TicketVault, so it's dropped. If that refund
  offsets the order's original purchase **in the same file** (the order's lines net to
  ~$0), the original purchase line is dropped too — the order was canceled. A refund
  whose original purchase isn't in the same file only removes the refund line.
- **Same order on multiple broker lines** are netted to one figure per order number
  before comparison.
- **Split orders in details** (one Ext PO # on several PO rows) are summed.
- Amounts parse from plain numbers, `$1,234.56`, `=123.45` literals, and `(123)` negatives.

## The mapping file

`Master_Mapping_List.xlsx` is bundled and read at startup to populate the Broker
dropdown (the `Short Name` column). Replace this file and restart to change the list.

## Run locally

```bash
pip install -r requirements.txt
python app.py        # http://localhost:5000
```

## Deploy: GitHub → Railway

1. Push this folder to a GitHub repo (include `Master_Mapping_List.xlsx`).
2. Railway → New Project → Deploy from GitHub repo → pick it.
3. Railway auto-detects Python (Nixpacks) and uses the start command in `railway.json`.
   No env vars needed; `$PORT` is provided automatically.

## Files

| File | Purpose |
|------|---------|
| `app.py` | Flask backend — parsing, reconciliation, workbook builder |
| `index.html` | Single-page upload UI with platform/broker dropdowns |
| `Master_Mapping_List.xlsx` | Source of the broker Short Name dropdown list |
| `requirements.txt` | Python dependencies |
| `Procfile` / `railway.json` | Start command for Railway |
