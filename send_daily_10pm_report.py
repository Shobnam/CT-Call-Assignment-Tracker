#!/usr/bin/env python3
from __future__ import annotations

import os
import sys
from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from app import (
    DEFAULT_CALLERS,
    DEFAULT_LANGUAGE_ALIASES,
    DEFAULT_SENDGRID_CONFIG,
    assign_calls_balanced,
    init_db,
    load_call_logs,
    load_setting,
    load_shared_workbook,
    send_sendgrid_report_email,
)


def run_daily_sendgrid_report() -> None:
    db_path = os.getenv("CALL_TRACKER_DB", str(BASE_DIR / "call_tracker.db"))
    init_db(db_path)

    sg_cfg = dict(DEFAULT_SENDGRID_CONFIG)
    saved_sg = load_setting("sendgrid_config", DEFAULT_SENDGRID_CONFIG, db_path)
    if isinstance(saved_sg, dict):
        sg_cfg.update(saved_sg)

    api_key = (os.getenv("SENDGRID_API_KEY") or sg_cfg.get("api_key") or "").strip()
    from_email = (os.getenv("SENDGRID_FROM_EMAIL") or sg_cfg.get("from_email") or "").strip()
    to_emails = (os.getenv("SENDGRID_TO_EMAILS") or sg_cfg.get("to_emails") or "").strip()
    cc_emails = (os.getenv("SENDGRID_CC_EMAILS") or sg_cfg.get("cc_emails") or "").strip()
    subject = (os.getenv("SENDGRID_SUBJECT") or sg_cfg.get("subject") or "Daily CT Manual Calls Outcome").strip()
    fmt = (os.getenv("SENDGRID_FORMAT") or sg_cfg.get("attachment_format") or "xlsx").strip().lower()

    shared = load_shared_workbook(db_path)
    if not shared or shared.get("df") is None or shared["df"].empty:
        print("No shared workbook found in SQLite DB. Skipping report.")
        return

    base_df = shared["df"].copy()
    tickets_df = shared.get("tickets_df", pd.DataFrame())
    dups_df = shared.get("duplicates_df", pd.DataFrame())

    callers_df = pd.DataFrame(load_setting("callers_master", DEFAULT_CALLERS, db_path))
    aliases = load_setting("lang_aliases", DEFAULT_LANGUAGE_ALIASES, db_path)
    overrides = load_setting("manual_overrides", {}, db_path)
    logs = load_call_logs(db_path)

    def _merge_logs(d: pd.DataFrame) -> pd.DataFrame:
        out = d.copy()
        outcomes, comments, next_dates, saved_callers, saved_reassigned = [], [], [], [], []
        for r in out.itertuples():
            rec = logs.get(r.row_uid)
            if rec:
                outcomes.append(rec.get("call_outcome") or "Pending")
                comments.append(rec.get("comment") or "")
                next_dates.append(rec.get("next_call_date") or "")
                saved_callers.append(rec.get("assigned_caller") or "")
                saved_reassigned.append(rec.get("reassigned_from") or "")
            else:
                outcomes.append("Pending")
                comments.append("")
                next_dates.append("")
                saved_callers.append("")
                saved_reassigned.append("")
        out["call_outcome"] = outcomes
        out["comment"] = comments
        out["next_call_date"] = next_dates
        out["saved_caller"] = saved_callers
        out["saved_reassigned_from"] = saved_reassigned
        return out

    merged_manual = _merge_logs(base_df)
    if "clean_preferred_caller" not in merged_manual.columns:
        merged_manual["clean_preferred_caller"] = ""
    for idx in merged_manual.index:
        cid = str(merged_manual.at[idx, "clean_identifier"] or "")
        if cid and cid in overrides:
            merged_manual.at[idx, "clean_preferred_caller"] = overrides[cid]

    if tickets_df is not None and not tickets_df.empty:
        merged_tickets = _merge_logs(tickets_df)
        for col in merged_manual.columns:
            if col not in merged_tickets.columns:
                merged_tickets[col] = ""
        for col in merged_tickets.columns:
            if col not in merged_manual.columns:
                merged_manual[col] = ""
        combined_df = pd.concat([merged_manual, merged_tickets], ignore_index=True)
    else:
        combined_df = merged_manual

    existing_map = {
        r.row_uid: r.saved_caller
        for r in combined_df.itertuples()
        if str(r.saved_caller or "").strip()
    }
    locked_uids = {
        r.row_uid
        for r in combined_df.itertuples()
        if ((r.call_outcome != "Pending") or bool(str(r.comment).strip())) and str(r.saved_caller or "").strip()
    }

    assigned_df, _ = assign_calls_balanced(
        df=combined_df,
        callers_df=callers_df,
        aliases=aliases,
        manual_overrides=overrides,
        existing_assignments=existing_map,
        locked_row_uids=locked_uids,
    )
    for idx in assigned_df.index:
        prev_r = str(assigned_df.at[idx, "saved_reassigned_from"] or "").strip()
        if prev_r:
            assigned_df.at[idx, "reassigned_from"] = prev_r

    ok, msg = send_sendgrid_report_email(
        api_key=api_key,
        from_email=from_email,
        to_raw=to_emails,
        cc_raw=cc_emails,
        subject=subject,
        assigned_df=assigned_df,
        callers_df=callers_df,
        duplicates_df=dups_df,
        fmt=fmt,
    )
    print(msg)
    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    run_daily_sendgrid_report()
```[cite: 14]

---

### 2. Doosri File: `.github/workflows/daily_10pm_sendgrid.yml`
* Wapas **Add file → Create new file** click karo.
* **Name your file...** box mein exact ye type karo (folder apne aap ban jayega):
  `.github/workflows/daily_10pm_sendgrid.yml`
* Editor mein ye paste karke **Commit changes** click kar do:

```yaml
name: Daily 10 PM IST CT Report via SendGrid

on:
  schedule:
    # 10:00 PM IST = 16:30 UTC
    - cron: "30 16 * * *"
  workflow_dispatch:

jobs:
  send-daily-report:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout repository
        uses: actions/checkout@v4

      - name: Set up Python
        uses: actions/setup-python@v5
        with:
          python-version: "3.11"

      - name: Install dependencies
        run: |
          python -m pip install --upgrade pip
          pip install pandas openpyxl

      - name: Send daily report at 10 PM IST
        env:
          SENDGRID_API_KEY: ${{ secrets.SENDGRID_API_KEY }}
          SENDGRID_FROM_EMAIL: ${{ secrets.SENDGRID_FROM_EMAIL }}
          SENDGRID_TO_EMAILS: ${{ secrets.SENDGRID_TO_EMAILS }}
          SENDGRID_CC_EMAILS: ${{ secrets.SENDGRID_CC_EMAILS }}
          SENDGRID_SUBJECT: "Daily CT Manual Calls Outcome"
          SENDGRID_FORMAT: "xlsx"
        run: python send_daily_10pm_report.py
```[cite: 15]

Dono files commit ho jaayein toh batao, phir **Secrets** add karke ek baar test run karwa dete hain!
