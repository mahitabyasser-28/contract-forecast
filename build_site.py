"""
Builds the December contracting forecast page for GitHub Pages.

Reads the TL contract tracker (Google Sheet), works out the day-by-day
plan, and writes site/index.html (one self-contained page) + site/robots.txt.

Where the data comes from:
  * On GitHub Actions: the Google Sheet named by SHEET_ID, read with the
    service account in the GOOGLE_SERVICE_ACCOUNT secret (read-only).
  * On your laptop, for a test:  python build_site.py --xlsx TL_Contract_Tracker_Dec_2026.xlsx

The sheet can be laid out either way, the script finds the columns by their headings:
  * one tab per team leader (like the tracker workbook): "Sales Manager: X |" in the
    first rows, the team leader is the tab name; or
  * one flat tab with "Team Leader" and "Sales Manager" columns.
Rows without a reservation number are skipped. Oman-Speakol and KSA-Speakol units are left out
(set EXCLUDE_PATTERN to change that); Speakol (Egypt) units are their own team and sales manager.
"""
import argparse, datetime as dt, json, os, re, sys
from pathlib import Path
from zoneinfo import ZoneInfo

WINDOW_START = os.environ.get("WINDOW_START") or "2026-12-20"
WINDOW_END = os.environ.get("WINDOW_END") or "2026-12-31"
SKIP_TABS = {"summary", "instructions", "how to", "lists", "dropdowns"}
EXCLUDE = re.compile(os.environ.get("EXCLUDE_PATTERN") or r"(oman|ksa)\s*[-\u2013_/ ]*\s*speakol|speakol\s*[-\u2013_/ ]*\s*(oman|ksa)", re.I)
SHOW_CLIENT_NAMES = (os.environ.get("SHOW_CLIENT_NAMES") or "1").strip() not in ("0", "false", "no")

# heading (lower-case, spaces squashed) -> field
ALIASES = {
    "resv": ["resrv. no.", "resrv no", "resv no", "reservation no", "reservation number", "resrv. no", "res no", "reservation"],
    "sales": ["sales", "sales name", "salesman", "sales person", "salesperson", "broker"],
    "tl": ["team leader", "tl", "team lead"],
    "team": ["team", "team name", "sales team"],
    "owner": ["owner", "unit owner", "reservation owner", "owner name"],
    "client": ["client name", "client", "customer name", "customer"],
    "sm": ["sales manager", "sm", "manager"],
    "project": ["project"],
    "type": ["type", "unit type"],
    "value": ["value", "unit value", "price", "total value"],
    "rdate": ["r. date", "r date", "reservation date", "resrv. date"],
    "expected": ["expected contract date", "expected contracting date", "expected date", "contract date expected", "expected contracted date"],
    "status": ["status"],
    "actual": ["actual contract date", "actual date", "contracted date"],
    "comment": ["tl comments", "comments", "comment", "notes", "feedback"],
}


def norm(s):
    return re.sub(r"\s+", " ", str(s or "").strip().lower())


def to_date(v):
    """Sheets serial number, datetime, or text like 24-Dec-2026 / 24/12/2026 / 2026-12-24 -> 'YYYY-MM-DD'."""
    if v in (None, ""):
        return None
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return (dt.date(1899, 12, 30) + dt.timedelta(days=int(v))).isoformat()
    s = str(v).strip()
    for f in ("%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d/%m/%Y", "%d/%m/%y", "%d %b %Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(s, f).date().isoformat()
        except ValueError:
            pass
    return None


def to_num(v):
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^0-9.]", "", str(v or ""))
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def parse_tab(title, grid):
    """grid = list of rows (lists of cell values). Returns unit dicts."""
    if norm(title) in SKIP_TABS:
        return []
    sm_line = ""
    head_i, cols = None, {}
    for i, row in enumerate(grid[:30]):
        cells = [norm(c) for c in row]
        for c in row:
            m = re.search(r"sales manager:\s*(.*?)\s*(\||$)", str(c or ""), re.I)
            if m:
                sm_line = m.group(1).strip()
        found = {}
        for j, c in enumerate(cells):
            for field, names in ALIASES.items():
                if c in names and field not in found:
                    found[field] = j
        if "resv" in found and len(found) >= 3:
            head_i, cols = i, found
            break
    if head_i is None:
        return []
    out = []
    for row in grid[head_i + 1:]:
        get = lambda f: row[cols[f]] if f in cols and cols[f] < len(row) else None
        resv = get("resv")
        if resv in (None, "") or not re.search(r"\d", str(resv)):
            continue
        status = str(get("status") or "").strip() or "Pending"
        tl = str(get("tl") or get("team") or title).strip()
        sm = str(get("sm") or sm_line or "Unassigned").strip()
        labels = " ".join(str(x or "") for x in (title, tl, sm, get("team"), get("owner"), get("sales")))
        if EXCLUDE.search(labels):
            continue
        if sm.lower().startswith("indirect team,"):
            sm = sm.split(",", 1)[1].strip() + " (Indirect)"
        if "speakol" in labels.lower():
            tl = sm = "Speakol"
        out.append({
            "resv": str(int(resv)) if isinstance(resv, float) and resv.is_integer() else str(resv).strip(),
            "tl": tl,
            "client": str(get("client") or "").strip() if SHOW_CLIENT_NAMES else "",
            "sm": sm,
            "sales": str(get("sales") or "").strip(),
            "project": str(get("project") or "").strip(),
            "type": str(get("type") or "").strip(),
            "value": to_num(get("value")),
            "rdate": to_date(get("rdate")),
            "expected": to_date(get("expected")),
            "status": status,
            "actual": to_date(get("actual")),
            "comment": str(get("comment") or "").strip(),
        })
    return out


def read_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]


def read_google_sheet(sheet_id):
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    info = json.loads(os.environ["GOOGLE_SERVICE_ACCOUNT"])
    creds = Credentials.from_service_account_info(info, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    s = AuthorizedSession(creds)
    base = f"https://sheets.googleapis.com/v4/spreadsheets/{sheet_id}"
    meta = s.get(base, params={"fields": "sheets.properties.title"}, timeout=60)
    if meta.status_code in (403, 404):
        sys.exit(f"❌ The service account {info.get('client_email')} cannot open the sheet. "
                 "Share the Google Sheet with that address (Viewer) and run again.")
    meta.raise_for_status()
    titles = [sh["properties"]["title"] for sh in meta.json()["sheets"]]
    titles = [t for t in titles if norm(t) not in SKIP_TABS]
    r = s.get(f"{base}/values:batchGet", timeout=120, params={
        "ranges": [f"'{t}'!A1:Z1000" for t in titles],
        "valueRenderOption": "UNFORMATTED_VALUE",
        "dateTimeRenderOption": "SERIAL_NUMBER",
    })
    r.raise_for_status()
    return [(t, vr.get("values", [])) for t, vr in zip(titles, r.json()["valueRanges"])]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--xlsx", help="read a local tracker workbook instead of the Google Sheet")
    ap.add_argument("--out", default="site")
    a = ap.parse_args()

    if a.xlsx:
        tabs, source = read_xlsx(a.xlsx), Path(a.xlsx).name
    else:
        sheet_id = os.environ.get("SHEET_ID", "").strip()
        if sheet_id and os.environ.get("GOOGLE_SERVICE_ACCOUNT"):
            tabs, source = read_google_sheet(sheet_id), "Google Sheet"
        else:
            # Until the Google key is added, use the newest tracker workbook uploaded to the repo
            books = sorted(Path(__file__).parent.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
            if not books:
                # Publish a short notice instead of failing every 30 minutes
                out = Path(a.out)
                out.mkdir(parents=True, exist_ok=True)
                (out / "robots.txt").write_text("User-agent: *\nDisallow: /\n")
                (out / "index.html").write_text(
                    "<!doctype html><meta charset='utf-8'><meta name='robots' content='noindex, nofollow'>"
                    "<meta name='viewport' content='width=device-width, initial-scale=1'>"
                    "<title>December contracting forecast</title>"
                    "<body style='font-family:system-ui,sans-serif;background:#F5F7FB;color:#1B2A4A;padding:40px'>"
                    "<h1 style='font-weight:600'>December contracting forecast</h1>"
                    "<p>Waiting for the Google Sheet connection. The forecast appears here automatically "
                    "within 30 minutes of it being connected.</p></body>", encoding="utf-8")
                print("⚠️ No Google key yet (SHEET_ID / GOOGLE_SERVICE_ACCOUNT): published a waiting page")
                return
            print(f"⚠️ No Google key yet: reading {books[0].name} from the repo instead of the live sheet")
            tabs, source = read_xlsx(books[0]), books[0].name + " (uploaded file)"

    units, seen = [], set()
    for title, grid in tabs:
        for u in parse_tab(title, grid):
            if u["resv"] in seen:
                continue
            seen.add(u["resv"])
            units.append(u)
    if not units:
        sys.exit("❌ No units found: check that the sheet has a 'Resrv. No.' heading.")

    now = dt.datetime.now(ZoneInfo("Africa/Cairo"))
    payload = {"units": units, "built": now.strftime("%d %b %Y, %H:%M"), "source": source,
               "start": WINDOW_START, "end": WINDOW_END}
    page = Path(__file__).with_name("template.html").read_text(encoding="utf-8")
    data = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    page = page.replace("/*__DATA__*/null", data)

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "index.html").write_text(page, encoding="utf-8")
    (out / "robots.txt").write_text("User-agent: *\nDisallow: /\n")
    with_date = sum(1 for u in units if u["expected"])
    print(f"✅ {len(units)} units from {source} ({with_date} with an expected date) → {out / 'index.html'}")


if __name__ == "__main__":
    main()
