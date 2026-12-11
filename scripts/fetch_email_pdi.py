python
import os
import re
import json
import imaplib
import email
from email.header import decode_header
from io import BytesIO
from datetime import datetime
import openpyxl

FEED_PATH = os.path.join("data", "pdi_feed.json")

IMAP_HOST = os.environ.get("IMAP_HOST", "")
IMAP_USER = os.environ.get("IMAP_USER", "")
IMAP_PASS = os.environ.get("IMAP_PASS", "")
SENDER_FILTER = os.environ.get("MAIL_SENDER_FILTER", "").strip().lower()
SUBJECT_FILTER = os.environ.get("MAIL_SUBJECT_FILTER", "PDI").strip().lower()

MONTHS = {
    "jan": ("Jan", 1), "january": ("Jan", 1),
    "feb": ("Feb", 2), "february": ("Feb", 2),
    "mar": ("Mar", 3), "march": ("Mar", 3),
    "apr": ("Apr", 4), "april": ("Apr", 4),
    "may": ("May", 5),
    "jun": ("Jun", 6), "june": ("Jun", 6),
    "jul": ("Jul", 7), "july": ("Jul", 7),
    "aug": ("Aug", 8), "august": ("Aug", 8),
    "sep": ("Sep", 9), "sept": ("Sep", 9), "september": ("Sep", 9),
    "oct": ("Oct", 10), "october": ("Oct", 10),
    "nov": ("Nov", 11), "november": ("Nov", 11),
    "dec": ("Dec", 12), "december": ("Dec", 12),
}


def norm_header(val):
    return re.sub(r"\s+", " ", str(val or "").strip().lower().replace(".", ""))


def parse_date_from_text(sheet_name, title_cell):
    for text in [sheet_name, title_cell]:
        m = re.search(r"(\d{1,2})\s*[-/\s]*([A-Za-z]{3,9})[\s,-]*(\d{4})?", str(text or ""))
        if m:
            mon_key = m.group(2).lower()
            if mon_key in MONTHS:
                mon_abbr, mon_num = MONTHS[mon_key]
                dd = int(m.group(1))
                yr = int(m.group(3)) if m.group(3) else 2026
                return f"{dd:02d}-{mon_abbr}-{yr}", f"{yr:04d}-{mon_num:02d}-{dd:02d}"
    return str(sheet_name).strip(), ""


def decode_mime_str(s):
    if not s:
        return ""
    parts = decode_header(s)
    out = []
    for text, enc in parts:
        if isinstance(text, bytes):
            out.append(text.decode(enc or "utf-8", errors="ignore"))
        else:
            out.append(str(text))
    return "".join(out)


def parse_numeric(val):
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = str(val or "").replace(",", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def parse_pdi_workbook(file_bytes, filename, verified_until_iso, existing_sigs):
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    new_lots = []
    skipped_sheets = []
    sn_keys = {"sn", "s n", "sr no", "sl no", "s no"}

    for sheet_name in wb.sheetnames:
        if "warranty" in sheet_name.lower():
            skipped_sheets.append(f"{sheet_name} (Warranty)")
            continue

        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        title_cell = rows[0][0] if rows[0] else ""
        fmt_date, iso_date = parse_date_from_text(sheet_name, title_cell)

        # Verify against already-saved cutoff (e.g. 2026-12-10)
        if iso_date and verified_until_iso and iso_date <= verified_until_iso:
            skipped_sheets.append(f"{sheet_name} (Verified <= {verified_until_iso})")
            continue

        header_idx = -1
        for i, row in enumerate(rows[:15]):
            norm = [norm_header(c) for c in row]
            if any(h in sn_keys for h in norm) and ("model" in norm or "result" in norm or "naavik lot id" in norm):
                header_idx = i
                break

        if header_idx == -1:
            skipped_sheets.append(f"{sheet_name} (No PDI header)")
            continue

        headers = [norm_header(c) for c in rows[header_idx]]

        def col(*names):
            for n in names:
                for idx_h, h in enumerate(headers):
                    if h == n or h.startswith(n):
                        return idx_h
            return -1

        idx = {
            "sn": next((i for i, h in enumerate(headers) if h in sn_keys), -1),
            "product": col("product"),
            "lot_type": col("lot type"),
            "po": col("po number"),
            "lot_id": col("naavik lot id", "lot id"),
            "model": col("model"),
            "colour": col("colour", "color"),
            "lot_qty": col("lot qty", "lot quantity"),
            "sample_qty": col("sample qty"),
            "aesth": col("aesthetic defect"),
            "func": col("function defect"),
            "defect_details": col("defect details"),
            "result": col("result"),
            "line": col("line"),
            "leader": col("leader name"),
            "inspector": col("inspected by"),
            "remarks": col("remarks"),
        }

        for r_i in range(header_idx + 1, len(rows)):
            r = rows[r_i]
            col0 = str(r[0] or "").strip().lower()
            if "final report" in col0:
                break

            model_val = str(r[idx["model"]] or "").strip() if idx["model"] != -1 else ""
            qty_val = parse_numeric(r[idx["lot_qty"]]) if idx["lot_qty"] != -1 else 0
            res_val = str(r[idx["result"]] or "").strip() if idx["result"] != -1 else ""
            if not model_val and not qty_val:
                continue

            lot_type = str(r[idx["lot_type"]] or "").strip() if idx["lot_type"] != -1 else ""
            if lot_type.lower() == "warranty":
                continue

            lot_id = str(r[idx["lot_id"]] or "").strip() if idx["lot_id"] != -1 else ""
            sn_val = r[idx["sn"]] if idx["sn"] != -1 else ""
            sig = f"{sheet_name.strip().lower()}|{r_i}|{lot_id.upper()}|{int(qty_val)}"
            if sig in existing_sigs:
                continue
            existing_sigs.add(sig)

            new_lots.append({
                "source": "mail_auto",
                "sourceFile": filename,
                "sheet": sheet_name.strip(),
                "rowIdx": r_i,
                "date": fmt_date,
                "isoDate": iso_date,
                "sn": sn_val,
                "product": str(r[idx["product"]] or "").strip() if idx["product"] != -1 else "",
                "lotType": lot_type,
                "po": str(r[idx["po"]] or "").strip() if idx["po"] != -1 else "",
                "lotId": lot_id,
                "model": model_val,
                "colour": str(r[idx["colour"]] or "").strip() if idx["colour"] != -1 else "",
                "lotQty": int(qty_val),
                "sampleQty": str(r[idx["sample_qty"]] or "").strip() if idx["sample_qty"] != -1 else "",
                "aesth": int(parse_numeric(r[idx["aesth"]])) if idx["aesth"] != -1 else 0,
                "func": int(parse_numeric(r[idx["func"]])) if idx["func"] != -1 else 0,
                "defectDetails": str(r[idx["defect_details"]] or "").strip() if idx["defect_details"] != -1 else "",
                "remarks": str(r[idx["remarks"]] or "").strip() if idx["remarks"] != -1 else "",
                "result": res_val,
                "line": str(r[idx["line"]] or "").strip() if idx["line"] != -1 else "",
                "leader": str(r[idx["leader"]] or "").strip() if idx["leader"] != -1 else "",
                "inspector": str(r[idx["inspector"]] or "").strip() if idx["inspector"] != -1 else "",
            })

    return new_lots, skipped_sheets


def main():
    if not (IMAP_HOST and IMAP_USER and IMAP_PASS):
        print("Missing IMAP credentials. Skipping.")
        return

    with open(FEED_PATH, "r", encoding="utf-8") as f:
        feed = json.load(f)

    verified_until = feed.get("verified_until", "2026-12-10")
    processed_ids = set(feed.get("processed_message_ids", []))
    processed_dates = set(feed.get("processed_dates", []))
    existing_lots = feed.get("lots", [])
    existing_sigs = {
        f"{str(x.get('sheet','')).strip().lower()}|{x.get('rowIdx','')}|{str(x.get('lotId','')).strip().upper()}|{int(x.get('lotQty',0))}"
        for x in existing_lots
    }

    mail = imaplib.IMAP4_SSL(IMAP_HOST)
    mail.login(IMAP_USER, IMAP_PASS)
    mail.select("INBOX")

    # Search emails since Dec 10, 2026
    status, data = mail.search(None, '(SINCE "10-Dec-2026")')
    if status != "OK":
        print("IMAP search failed.")
        return

    added_total = 0
    for msg_num in data[0].split():
        res, msg_data = mail.fetch(msg_num, "(RFC822)")
        if res != "OK":
            continue
        msg = email.message_from_bytes(msg_data[0][1])
        msg_id = (msg.get("Message-ID") or f"msg_{msg_num.decode()}").strip()
        if msg_id in processed_ids:
            continue

        sender = decode_mime_str(msg.get("From", "")).lower()
        subject = decode_mime_str(msg.get("Subject", "")).lower()

        if SENDER_FILTER and SENDER_FILTER not in sender:
            continue
        if SUBJECT_FILTER and SUBJECT_FILTER not in subject:
            continue

        found_excel = False
        for part in msg.walk():
            if part.get_content_maintype() == "multipart":
                continue
            fname = decode_mime_str(part.get_filename() or "")
            if fname.lower().endswith((".xlsx", ".xlsm")):
                found_excel = True
                payload = part.get_payload(decode=True)
                lots, skipped = parse_pdi_workbook(payload, fname, verified_until, existing_sigs)
                if lots:
                    existing_lots.extend(lots)
                    added_total += len(lots)
                    for l in lots:
                        if l.get("date"):
                            processed_dates.add(l["date"])
                print(f"Email '{subject}' | File '{fname}' -> Added: {len(lots)} | Skipped: {skipped}")

        if found_excel:
            processed_ids.add(msg_id)

    mail.logout()

    feed["processed_message_ids"] = list(processed_ids)
    feed["processed_dates"] = sorted(list(processed_dates))
    feed["lots"] = existing_lots
    feed["last_sync_at"] = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")

    with open(FEED_PATH, "w", encoding="utf-8") as f:
        json.dump(feed, f, indent=2)

    print(f"Done. Total new lots added: {added_total}")


if __name__ == "__main__":
    main()
```

---

### 3. `.github/workflows/fetch_pdi_mail.yml` (Shift-End Automation)
Runs automatically at **7:00 PM IST** (`13:30 UTC`) and **7:00 AM IST** (`01:30 UTC`) every day, and can also be triggered manually anytime from GitHub's **Actions** tab.

```yaml
name: Fetch Shift-End PDI Email Report

on:
  schedule:
    - cron: "30 13 * * *"   # 7:00 PM IST (Day Shift End)
    - cron: "30 1 * * *"    # 7:00 AM IST (Night Shift End)
  workflow_dispatch:        # Manual Run button in GitHub Actions

permissions:
  contents: write

jobs:
  fetch-mail:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout repository
        uses: actions/checkout@v4

      - name: Set up Python
        uses: actions/setup-python@v5
        with:
          python-version: "3.11"

      - name: Install openpyxl
        run: pip install openpyxl

      - name: Fetch & verify shift-end PDI email
        env:
          IMAP_HOST: ${{ secrets.IMAP_HOST }}
          IMAP_USER: ${{ secrets.IMAP_USER }}
          IMAP_PASS: ${{ secrets.IMAP_PASS }}
          MAIL_SENDER_FILTER: ${{ secrets.MAIL_SENDER_FILTER }}
          MAIL_SUBJECT_FILTER: ${{ secrets.MAIL_SUBJECT_FILTER }}
        run: python scripts/fetch_email_pdi.py

      - name: Commit updated PDI feed
        run: |
          git config user.name "PDI Auto-Bot"
          git config user.email "bot@users.noreply.github.com"
          git add data/pdi_feed.json
          git diff --staged --quiet || git commit -m "Auto-sync shift-end PDI report"
          git push
