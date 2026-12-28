from __future__ import annotations

import io
import json
import sqlite3
import zipfile
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

EXPECTED_25_COLUMNS: List[str] = [
    "patient_id",
    "identifier",
    "patient_name",
    "engagement_status",
    "language_preference",
    "source",
    "panel_booking_status",
    "reporting_date",
    "ct_appointment_id",
    "ct_session_name",
    "scheduled_datetime",
    "physiotherapy_session",
    "physiotherapist_reference",
    "all_phone_numbers",
    "ai_attempts_for_ct_session",
    "ai_picked_for_ct_session",
    "manual_attempts_per_ct",
    "final_action",
    "final_action_reason",
    "cancellation_criteria_status",
    "cancellation_criteria_reason",
    "ai_selected_slot_date",
    "ai_call_date",
    "ai_call_summary",
    "ai_selected_date_display",
]

DEFAULT_CALLERS: List[Dict[str, Any]] = [
    {"caller": 'Anmol', "primary": 'MARATHI', "secondary_1": 'HINDI', "tertiary": 'ENGLISH', "quaternary": 'NONE', "availability": "Full Day Available"},
    {"caller": 'Dinesh', "primary": 'TELUGU', "secondary_1": 'KANNADA', "tertiary": 'HINDI', "quaternary": 'ENGLISH', "availability": "Full Day Available"},
    {"caller": 'Sneha', "primary": 'GUJARATI', "secondary_1": 'MARATHI', "tertiary": 'HINDI', "quaternary": 'NONE', "availability": "Full Day Available"},
    {"caller": 'Pooja', "primary": 'HINDI', "secondary_1": 'ENGLISH', "tertiary": 'NONE', "quaternary": 'NONE', "availability": "Full Day Available"},
    {"caller": 'Likhitha', "primary": 'TAMIL', "secondary_1": 'MALAYALAM', "tertiary": 'HINDI', "quaternary": 'ENGLISH', "availability": "Full Day Available"},
    {"caller": 'Suchalita', "primary": 'BENGALI', "secondary_1": 'HINDI', "tertiary": 'ENGLISH', "quaternary": 'NONE', "availability": "Full Day Available"},
]

DEFAULT_LANGUAGE_ALIASES: Dict[str, str] = {
    "PUNJABI": "HINDI",
    "OTHERS:PUNJABI": "HINDI",
    "OTHERS: PUNJABI": "HINDI",
}

CALL_OUTCOMES: List[str] = [
    "Pending",
    "Connected / Confirmed",
    "Rescheduled",
    "Callback",
    "Cancel Confirmed",
    "Not Reachable",
    "Wrong Number",
    "No Action Needed",
]

DONE_OUTCOMES = {
    "Connected / Confirmed",
    "Rescheduled",
    "Callback",
    "Cancel Confirmed",
    "Not Reachable",
    "Wrong Number",
    "No Action Needed",
}

LANGUAGE_OPTIONS = ["NONE", "HINDI", "ENGLISH", "MARATHI", "TAMIL", "TELUGU", "KANNADA", "MALAYALAM", "BENGALI", "GUJARATI", "PUNJABI", "ODIA", "ASSAMESE", "URDU"]
AVAILABILITY_STATUSES: List[str] = [
    "Full Day Available",
    "First Half Leave",
    "Second Half Leave",
    "Full Day Leave",
]


def norm_text(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if s.lower() in {"nan", "none", "nat", "null"}:
        return ""
    return s


def norm_lang(val: Any) -> str:
    s = norm_text(val).upper()
    if not s or s in {"0", "0.0", "UNKNOWN", "N/A", "NA", "NONE"}:
        return "UNKNOWN"
    # If "A / B" or "A/B" style language is provided, take the first language
    if "/" in s:
        parts = [p.strip() for p in s.split("/") if p.strip()]
        if parts:
            s = parts[0]
    if not s or s in {"0", "0.0", "UNKNOWN", "N/A", "NA", "NONE"}:
        return "UNKNOWN"
    return s


def norm_id(val: Any) -> str:
    return norm_text(val).upper()


def is_caller_active(availability: str) -> bool:
    return availability in {"Full Day Available", "First Half Leave", "Second Half Leave"}


def load_excel_data(
    file_bytes: bytes, sheet_name: Optional[str] = None
) -> Tuple[pd.DataFrame, pd.DataFrame, List[str]]:
    excel_file = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    sheets = excel_file.sheet_names
    target_sheet = sheet_name if sheet_name in sheets else (
        "Manual Calling List" if "Manual Calling List" in sheets else None
    )
    if target_sheet is None or target_sheet.strip().casefold() == AI_SHEET_NAME.casefold():
        raise ValueError("Manual Calling List sheet required for caller assignments")
    raw_df = pd.read_excel(excel_file, sheet_name=target_sheet)

    for col in EXPECTED_25_COLUMNS:
        if col not in raw_df.columns:
            raw_df[col] = None

    df = raw_df.copy()
    df["row_order"] = range(1, len(df) + 1)
    df["clean_identifier"] = df["identifier"].apply(norm_id)
    df["clean_language"] = df["language_preference"].apply(norm_lang)
    df["clean_action"] = df["final_action"].apply(lambda x: norm_text(x).upper() or "UNSPECIFIED")
    df["action_filter_group"] = df["clean_action"].apply(
        lambda x: "MANUAL CALL" if x in {"KEEP", "MANUAL CALL"} else ("AI SELECTED - NOT IN PANEL" if x.startswith("AI SELECTED - NOT IN PANEL") else x)
    )
    df["clean_reason"] = df["final_action_reason"].apply(lambda x: norm_text(x) or "No reason provided")
    df["clean_status"] = df["engagement_status"].apply(lambda x: norm_text(x) or "UNKNOWN")
    df["clean_name"] = df["patient_name"].apply(lambda x: norm_text(x) or "Unknown Patient")
    df["clean_phone"] = df["all_phone_numbers"].apply(norm_text)

    # Optional Preferred Caller column support from sheet/add-on
    pref_col_candidates = [
        c for c in raw_df.columns
        if str(c).strip().lower() in {"preferred_caller", "preferred caller", "caller_override"}
    ]
    if pref_col_candidates:
        pcol = pref_col_candidates[0]
        df["clean_preferred_caller"] = raw_df[pcol].apply(norm_text)
    else:
        df["clean_preferred_caller"] = ""

    def _fmt_dt(val: Any) -> str:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        try:
            dt = pd.to_datetime(val)
            if pd.isna(dt):
                return norm_text(val)
            if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
                return dt.strftime("%Y-%m-%d")
            return dt.strftime("%Y-%m-%d %H:%M")
        except Exception:
            return norm_text(val)

    for col in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = df[col].apply(_fmt_dt)
        elif df[col].dtype == object:
            df[col] = df[col].apply(
                lambda v: _fmt_dt(v) if isinstance(v, (datetime, pd.Timestamp)) else (None if (isinstance(v, float) and pd.isna(v)) else v)
            )

    df["clean_scheduled_dt"] = df["scheduled_datetime"].apply(_fmt_dt)
    df["clean_reporting_dt"] = df["reporting_date"].apply(_fmt_dt)
    df["session_slot"] = df.apply(
        lambda r: " | ".join(
            [p for p in [norm_text(r["ct_session_name"]), r["clean_scheduled_dt"]] if p]
        ),
        axis=1,
    )

    # Identify duplicate identifiers across the sheet
    id_counts = df["clean_identifier"].value_counts()
    dup_ids = set(id_counts[id_counts > 1].index)
    df["is_duplicate_id"] = df["clean_identifier"].isin(dup_ids)
    df["duplicate_count"] = df["clean_identifier"].map(id_counts).fillna(1).astype(int)

    duplicates_df = df[df["is_duplicate_id"]].sort_values(["clean_identifier", "row_order"]).copy()

    # Create row_uid so even duplicate rows can be tracked distinctly if needed
    df["source_tab"] = "Manual Calling List"
    df["requested_session_date_clean"] = df["clean_scheduled_dt"]
    df["ticket_id_clean"] = ""
    df["requested_by_clean"] = ""
    df["priority_clean"] = ""
    df["ticket_status_clean"] = ""
    df["special_instructions_clean"] = ""
    df["row_uid"] = [
        f"MAN__{r.clean_identifier or 'NOID'}__R{r.row_order}" for r in df.itertuples()
    ]
    return df, duplicates_df, sheets


def load_tickets_data(
    file_bytes: bytes, sheet_name: Optional[str] = None
) -> pd.DataFrame:
    """
    Loads the `Tickets` sheet from the uploaded workbook and builds a clean,
    JSON-safe DataFrame containing normalized ticket fields.
    """
    if file_bytes[:2] != b"PK":
        # Standalone ticket CSV, with UTF-8 BOM support.
        raw_tdf = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8-sig", dtype=str)
    else:
        excel_file = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        sheets = excel_file.sheet_names
        ticket_candidates = [name for name in sheets if str(name).strip().lower() in {"tickets", "ticket"}]
        target_sheet = sheet_name if sheet_name in sheets else (ticket_candidates[0] if ticket_candidates else sheets[0])
        raw_tdf = pd.read_excel(excel_file, sheet_name=target_sheet, dtype=str)
    if raw_tdf is None or raw_tdf.empty:
        return pd.DataFrame()

    col_map_lower = {str(c).strip().lower(): c for c in raw_tdf.columns}

    def _pick_col(candidates: List[str]) -> Optional[str]:
        for cand in candidates:
            if cand.lower() in col_map_lower:
                return col_map_lower[cand.lower()]
        return None

    c_pid = _pick_col(["patient id", "patient_id", "identifier"])
    c_tid = _pick_col(["ticket id", "ticket_id", "id"])
    c_req_by = _pick_col(["requested by", "requested_by"])
    c_req_dt = _pick_col(["requested sessions date", "requested session date", "requested_sessions_date"])
    c_onb_dt = _pick_col(["patient onboarding/ renewal start date", "patient onboarding / renewal start date", "onboarding_date"])
    c_lang = _pick_col(["language preference", "language_preference", "language"])
    c_inst = _pick_col(["special instructions", "special_instructions", "instructions"])
    c_prio = _pick_col(["priority"])
    c_status = _pick_col(["status"])
    c_remarks = _pick_col(["remarks", "comment"])

    def _fmt_t_dt(val: Any) -> str:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        try:
            dt = pd.to_datetime(val)
            if pd.isna(dt):
                return norm_text(val)
            if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
                return dt.strftime("%Y-%m-%d")
            return dt.strftime("%Y-%m-%d %H:%M")
        except Exception:
            return norm_text(val)

    rows: List[Dict[str, Any]] = []
    for idx, r in enumerate(raw_tdf.itertuples(index=False), start=1):
        # Access via positional tuple index safely
        cols_list = list(raw_tdf.columns)

        def _get_val(col_name: Optional[str]) -> Any:
            if not col_name or col_name not in cols_list:
                return None
            return r[cols_list.index(col_name)]

        pid_clean = norm_id(_get_val(c_pid))
        tid_clean = norm_text(_get_val(c_tid))
        req_by_clean = norm_text(_get_val(c_req_by))
        req_dt_clean = _fmt_t_dt(_get_val(c_req_dt))
        onb_dt_clean = _fmt_t_dt(_get_val(c_onb_dt))
        lang_clean = norm_lang(_get_val(c_lang))
        inst_clean = norm_text(_get_val(c_inst))
        prio_clean = norm_text(_get_val(c_prio)) or "Normal"
        status_clean = norm_text(_get_val(c_status)) or "New"
        remarks_clean = norm_text(_get_val(c_remarks))

        parts = []
        if req_dt_clean:
            parts.append(f"Req Date: {req_dt_clean}")
        if req_by_clean:
            parts.append(f"By: {req_by_clean}")
        if prio_clean and prio_clean.lower() not in {"norrmal", "normal"}:
            parts.append(f"Priority: {prio_clean}")
        if inst_clean and inst_clean.lower() not in {"nil", "nil.", "na", "anytime"}:
            parts.append(inst_clean)
        reason_str = " | ".join(parts) if parts else "Ticket calling request"

        rows.append(
            {
                "row_order": idx,
                "source_tab": "Tickets",
                "clean_identifier": pid_clean,
                "clean_name": f"Ticket Patient ({pid_clean})" if pid_clean else "Ticket Patient",
                "ticket_id_clean": tid_clean,
                "requested_by_clean": req_by_clean,
                "requested_session_date_clean": req_dt_clean,
                "onboarding_date_clean": onb_dt_clean,
                "clean_language": lang_clean,
                "special_instructions_clean": inst_clean,
                "priority_clean": prio_clean,
                "ticket_status_clean": status_clean,
                "remarks_clean": remarks_clean,
                "clean_action": "TICKET CALL (MANUAL)",
                "action_filter_group": "TICKET CALL",
                "clean_reason": reason_str,
                "clean_reporting_dt": "",
                "session_slot": f"Req Session: {req_dt_clean}" if req_dt_clean else "Ticket Request",
                "clean_phone": "",
                "clean_preferred_caller": "",
                "row_uid": f"TKT__{pid_clean or 'NOID'}__R{idx}",
            }
        )

    return pd.DataFrame(rows)


AI_SHEET_NAME = "Daily AI Calling List"
AI_CATEGORIES = [
    "1. CT SCHEDULED DAY AFTER TOMORROW",
    "2. PLAN 7+ DAYS - ZERO CT COMPLETED",
    "3. ZERO CT - ELIGIBLE ENGAGEMENT STATUS",
    "4. CT BELOW PLAN EXPECTATION",
]

def load_special_requests(file_bytes: bytes) -> pd.DataFrame:
    book = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    sheet = next((x for x in book.sheet_names if x.strip().casefold() == "special requests"), None)
    if sheet is None:
        return pd.DataFrame(columns=["identifier", "reason", "resolution"])
    df = pd.read_excel(book, sheet_name=sheet)
    if len(df.columns) < 3:
        return pd.DataFrame(columns=["identifier", "reason", "resolution"])
    out = df.iloc[:, :3].copy()
    out.columns = ["identifier", "reason", "resolution"]
    out["identifier"] = out["identifier"].apply(norm_id)
    return out[out["identifier"] != ""]

def load_ai_calling_data(file_bytes: bytes) -> pd.DataFrame:
    excel = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    sheet = next((name for name in excel.sheet_names
                  if name.strip().casefold() == AI_SHEET_NAME.casefold()), None)
    if sheet is None:
        return pd.DataFrame()
    df = pd.read_excel(excel, sheet_name=sheet, dtype={"identifier": str})
    df.columns = [str(c).strip().lower() for c in df.columns]
    required = {"identifier", "language_preference", "calling_category"}
    missing = required.difference(df.columns)
    if missing:
        raise ValueError("Daily AI Calling List missing columns: " + ", ".join(sorted(missing)))
    df["identifier"] = df["identifier"].apply(norm_id)
    df = df[df["identifier"] != ""].copy()
    df["language_preference"] = df["language_preference"].apply(norm_lang)
    df["calling_category"] = df["calling_category"].fillna("").astype(str)
    df = df.drop_duplicates(subset=["identifier"], keep="first").reset_index(drop=True)
    return df

def ai_export_data(df: pd.DataFrame, upload_date) -> pd.DataFrame:
    # Calendar dates, not verified physiotherapist appointment availability.
    dates = ", ".join((upload_date + timedelta(days=i)).strftime("%d-%b-%Y") for i in (2, 3, 4))
    return pd.DataFrame({
        "Patient ID": df["identifier"].astype(str).tolist(),
        "Language Preference": df["language_preference"].tolist(),
        "Slot Available": [dates] * len(df),
    })

def ai_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="AI_Calling_Export", index=False)
    return buf.getvalue()

def resolve_target_language(raw_lang: str, aliases: Dict[str, str]) -> str:
    cleaned_aliases = {
        norm_lang(k): norm_lang(v)
        for k, v in (aliases or {}).items()
        if norm_lang(k) != "UNKNOWN" and norm_lang(v) != "UNKNOWN"
    }
    lang = norm_lang(raw_lang)
    # Built-in Punjabi -> Hindi rule
    if "PUNJABI" in lang:
        lang = "HINDI"
    visited = set()
    while lang in cleaned_aliases and lang not in visited:
        visited.add(lang)
        lang = cleaned_aliases[lang]
    return lang


def _caller_language_tier(caller_row: Dict[str, Any], target_lang: str) -> Optional[int]:
    if target_lang == "UNKNOWN":
        return None
    tiers = ["primary", "secondary_1", "tertiary", "quaternary"]
    for idx, tier_col in enumerate(tiers, start=1):
        val = norm_lang(caller_row.get(tier_col, "NONE"))
        if val == target_lang:
            return idx
    return None


def assign_calls_balanced(
    df: pd.DataFrame,
    callers_df: pd.DataFrame,
    aliases: Dict[str, str],
    manual_overrides: Optional[Dict[str, str]] = None,
    existing_assignments: Optional[Dict[str, str]] = None,
    locked_row_uids: Optional[set] = None,
) -> Tuple[pd.DataFrame, Dict[str, List[str]]]:
    """
    Assigns rows in sequence following:
    1) Sticky rule: if ID/row has an entry in today's Activity Log (locked_row_uids), keep that caller.
    2) Preferred Caller: if given in ADD ON / Preferred Caller column (or manual override), assign that caller if active.
    3) Eligible callers: callers whose Primary/Secondary 1/Tertiary/Quaternary has patient language and status is Available/active;
       if no language match exists, all active Available callers become eligible.
    4) Lowest load: minimum current assigned count (equivalent to COUNTIF up to previous row) among eligible callers.
    5) Tie-break: highest language rank (Primary=1 < Secondary 1=2 < Tertiary=3 < Quaternary=4; no-match=99);
       if no eligible caller exists at all, "Unassigned".
    """
    manual_overrides = manual_overrides or {}
    existing_assignments = existing_assignments or {}
    locked_row_uids = locked_row_uids or set()

    active_callers = [
        r._asdict()
        for r in callers_df.itertuples()
        if is_caller_active(str(r.availability))
    ]
    active_by_name_lower = {str(c["caller"]).strip().lower(): c["caller"] for c in active_callers}
    active_names = [c["caller"] for c in active_callers]
    load_counts: Dict[str, int] = {name: 0 for name in active_names}

    assigned_caller_list: List[str] = []
    match_reason_list: List[str] = []
    resolved_lang_list: List[str] = []
    unknown_lang_ids: Dict[str, List[str]] = {}

    for row in df.itertuples():
        uid = row.row_uid
        raw_lang = row.clean_language
        resolved_lang = resolve_target_language(raw_lang, aliases)
        resolved_lang_list.append(resolved_lang)

        # 1) Sticky rule: if today's Activity Log has an entry for this row/ID, keep that caller
        prev_caller = existing_assignments.get(uid, "")
        if uid in locked_row_uids and prev_caller in active_names:
            assigned_caller_list.append(prev_caller)
            load_counts[prev_caller] += 1
            match_reason_list.append(f"Sticky (Activity Log) -> {prev_caller}")
            continue

        # 2) Preferred Caller from ADD ON / Preferred Caller column or manual override
        pref_raw = norm_text(getattr(row, "clean_preferred_caller", "") or manual_overrides.get(uid, "") or manual_overrides.get(resolved_lang, ""))
        if pref_raw:
            matched_pref = active_by_name_lower.get(pref_raw.lower())
            if matched_pref:
                assigned_caller_list.append(matched_pref)
                load_counts[matched_pref] += 1
                match_reason_list.append(f"Preferred Caller -> {matched_pref}")
                continue

        if not active_callers:
            assigned_caller_list.append("Unassigned")
            match_reason_list.append("No active caller available")
            continue

        # 3) Eligible callers: language in Primary/Secondary 1/Tertiary/Quaternary & active
        matched_candidates: List[Tuple[str, int]] = []
        for c in active_callers:
            tier = _caller_language_tier(c, resolved_lang)
            if tier is not None:
                matched_candidates.append((c["caller"], tier))

        if matched_candidates:
            # Lowest current load among language-matched callers; tie-break by best language rank (1..4)
            min_load = min(load_counts.get(name, 0) for name, _ in matched_candidates)
            lowest_pool = [
                (name, tier)
                for name, tier in matched_candidates
                if load_counts.get(name, 0) == min_load
            ]
            chosen_caller, chosen_tier = min(lowest_pool, key=lambda item: (item[1], active_names.index(item[0])))
            assigned_caller_list.append(chosen_caller)
            load_counts[chosen_caller] += 1
            tier_labels = {1: "Primary", 2: "Secondary 1", 3: "Tertiary", 4: "Quaternary"}
            alias_note = f" (from {raw_lang})" if resolved_lang != raw_lang else ""
            match_reason_list.append(
                f"{tier_labels.get(chosen_tier, chosen_tier)} Match [{resolved_lang}{alias_note}] (Load={min_load})"
            )
        else:
            # No language match -> all active callers become eligible; pick lowest load, tie-break by order
            min_load = min(load_counts.get(name, 0) for name in active_names)
            fallback_pool = [name for name in active_names if load_counts.get(name, 0) == min_load]
            chosen_caller = fallback_pool[0] if fallback_pool else "Unassigned"
            if chosen_caller != "Unassigned":
                assigned_caller_list.append(chosen_caller)
                load_counts[chosen_caller] += 1
                match_reason_list.append(f"Fallback Balanced [{resolved_lang}] (Load={min_load})")
            else:
                assigned_caller_list.append("Unassigned")
                match_reason_list.append(f"No matching caller for {resolved_lang}")
                unknown_lang_ids.setdefault(resolved_lang, []).append(row.clean_identifier or uid)

    out = df.copy()
    out["resolved_language"] = resolved_lang_list
    out["assigned_caller"] = assigned_caller_list
    out["assignment_basis"] = match_reason_list
    out["reassigned_from"] = out.get("reassigned_from", pd.Series([""] * len(out), index=out.index))
    return out, unknown_lang_ids


def get_reassignment_pool(
    df: pd.DataFrame, callers_df: pd.DataFrame
) -> Tuple[pd.DataFrame, List[str], List[str]]:
    """
    Finds pending/remaining rows assigned to callers who are on Full Day Leave or Second Half Leave
    (or inactive), and returns eligible active callers who can receive reassigned work.
    """
    status_map = {
        str(r.caller): str(r.availability) for r in callers_df.itertuples()
    }
    inactive_or_half_leave = {
        caller
        for caller, st in status_map.items()
        if st in {"Full Day Leave", "Second Half Leave"} or not is_caller_active(st)
    }
    eligible_receivers = [
        str(r.caller)
        for r in callers_df.itertuples()
        if str(r.availability) in {"Full Day Available", "First Half Leave"}
    ]
    # Fallback to any active caller if no Full Day Available / First Half Leave exists
    if not eligible_receivers:
        eligible_receivers = [
            str(r.caller)
            for r in callers_df.itertuples()
            if is_caller_active(str(r.availability))
        ]

    pool_mask = df["assigned_caller"].isin(inactive_or_half_leave) & (
        df["call_outcome"].fillna("Pending") == "Pending"
    )
    pool_df = df[pool_mask].copy()
    return pool_df, sorted(inactive_or_half_leave), eligible_receivers


def apply_uniform_reassignment(
    df: pd.DataFrame, callers_df: pd.DataFrame
) -> Tuple[pd.DataFrame, int]:
    """
    Uniformly redistributes pending rows of leave / second-half-leave callers across
    eligible active callers based on current pending workload.
    """
    pool_df, _, receivers = get_reassignment_pool(df, callers_df)
    if pool_df.empty or not receivers:
        return df.copy(), 0

    updated = df.copy()
    # Current pending count per receiver
    pending_counts: Dict[str, int] = {
        name: int(
            ((updated["assigned_caller"] == name) & (updated["call_outcome"] == "Pending")).sum()
        )
        for name in receivers
    }

    reassigned_count = 0
    for idx in pool_df.index:
        prev_caller = str(updated.at[idx, "assigned_caller"])
        # Prefer callers who also speak the language if tied, otherwise lowest pending load
        target_lang = str(updated.at[idx, "resolved_language"])
        caller_rows = {
            str(r.caller): r._asdict() for r in callers_df.itertuples()
        }

        def _sort_key(name: str) -> Tuple[int, int, int]:
            tier = _caller_language_tier(caller_rows.get(name, {}), target_lang)
            lang_rank = tier if tier is not None else 99
            return (pending_counts.get(name, 0), lang_rank, receivers.index(name))

        chosen = min(receivers, key=_sort_key)
        prev_history = str(updated.at[idx, "reassigned_from"] or "").strip()
        history_parts = [p for p in prev_history.split(" -> ") if p]
        if not history_parts or history_parts[-1] != prev_caller:
            history_parts.append(prev_caller)
        updated.at[idx, "reassigned_from"] = " -> ".join(history_parts)
        updated.at[idx, "assigned_caller"] = chosen
        updated.at[idx, "assignment_basis"] = f"Uniform Reassignment (from {prev_caller})"
        pending_counts[chosen] = pending_counts.get(chosen, 0) + 1
        reassigned_count += 1

    return updated, reassigned_count


# --- SQLite Persistence ---
# --- Persistent PostgreSQL storage (Supabase server-side connection) ---
from datetime import timezone, timedelta
import psycopg
from psycopg.rows import dict_row

IST = timezone(timedelta(hours=5, minutes=30))
def today_ist():
    return datetime.now(IST).date()

def pg_connect():
    cfg = st.secrets["postgres"]
    return psycopg.connect(host=cfg["host"], port=int(cfg.get("port", 5432)),
                           dbname=cfg["dbname"], user=cfg["user"],
                           password=cfg["password"], sslmode="require",
                           connect_timeout=12, row_factory=dict_row)

def init_db(db_path=None):
    # Tables were created in Supabase SQL Editor. Validate connectivity only.
    with pg_connect() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM public.ct_call_logs LIMIT 0")

def save_call_log(row_uid, identifier, assigned_caller, reassigned_from,
                  call_outcome, comment, next_call_date="", called_to="", db_path=None):
    identifier = norm_id(identifier)
    if not identifier or not norm_text(comment) or call_outcome not in DONE_OUTCOMES or called_to not in ("Patient", "Caregiver", "Patient & Caregiver"):
        return
    with pg_connect() as conn:
        conn.execute("""INSERT INTO public.ct_call_logs
            (call_date, patient_identifier, assigned_caller, reassigned_from,
             call_outcome, comment, next_call_date, called_to, updated_at)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,NOW())
            ON CONFLICT (call_date, patient_identifier) DO UPDATE SET
            assigned_caller=EXCLUDED.assigned_caller,
            reassigned_from=EXCLUDED.reassigned_from,
            call_outcome=EXCLUDED.call_outcome, comment=EXCLUDED.comment,
            next_call_date=EXCLUDED.next_call_date, called_to=EXCLUDED.called_to, updated_at=NOW()""",
            (today_ist(), identifier, assigned_caller, reassigned_from,
             call_outcome, comment, next_call_date, called_to))

def load_call_logs(db_path=None):
    with pg_connect() as conn:
        rows = conn.execute("""SELECT patient_identifier, assigned_caller, reassigned_from,
            call_outcome, comment, next_call_date, called_to, updated_at
            FROM public.ct_call_logs WHERE call_date=%s""", (today_ist(),)).fetchall()
    return {r["patient_identifier"]: {"identifier": r["patient_identifier"],
        "assigned_caller": r["assigned_caller"] or "", "reassigned_from": r["reassigned_from"] or "",
        "call_outcome": r["call_outcome"] or "Pending", "comment": r["comment"] or "",
        "next_call_date": r["next_call_date"] or "", "called_to": r["called_to"] or "",
        "updated_at": str(r["updated_at"] or "")} for r in rows}

def save_setting(key, payload, db_path=None):
    from psycopg.types.json import Jsonb
    with pg_connect() as conn:
        conn.execute("""INSERT INTO public.ct_app_settings(key,value_json,updated_at)
          VALUES (%s,%s,NOW()) ON CONFLICT(key) DO UPDATE
          SET value_json=EXCLUDED.value_json,updated_at=NOW()""", (key, Jsonb(payload)))

def load_setting(key, default, db_path=None):
    with pg_connect() as conn:
        row = conn.execute("SELECT value_json FROM public.ct_app_settings WHERE key=%s", (key,)).fetchone()
    return row["value_json"] if row and row["value_json"] is not None else default

def save_shared_workbook(df, duplicates_df, sheets, file_name, sheet_name,
                         tickets_df=None, file_bytes=None, db_path=None):
    if file_bytes is None:
        raise ValueError("Workbook bytes required for persistent storage")
    with pg_connect() as conn:
        conn.execute("""INSERT INTO public.ct_shared_workbook
          (id,file_name,sheet_name,uploaded_at,file_bytes) VALUES (1,%s,%s,NOW(),%s)
          ON CONFLICT(id) DO UPDATE SET file_name=EXCLUDED.file_name,
          sheet_name=EXCLUDED.sheet_name,uploaded_at=NOW(),file_bytes=EXCLUDED.file_bytes""",
          (file_name, sheet_name, file_bytes))
        # Workbook bytes are stored, but Pending/blank call logs are never inserted.

# Cross-day pending queue. Stored in the existing shared settings table.
PENDING_KEY = "ct_pending_tasks_v2"

def _task_group(row):
    if str(row.get("source_tab", "")) == "Tickets":
        return "Tickets"
    if "AI SELECTED" in str(row.get("clean_action", "")).upper():
        return "AI Selected"
    return ""

def _task_key(row):
    group = _task_group(row)
    identifier = norm_id(row.get("clean_identifier", ""))
    return f"{group}|{identifier}" if group and identifier else ""

def _task_version(row):
    if _task_group(row) == "Tickets":
        return str(row.get("ticket_id_clean") or row.get("requested_session_date_clean") or "")
    return str(row.get("ai_selected_slot_date") or row.get("ai_selected_date_display") or row.get("clean_scheduled_dt") or "")

def _json_row(row):
    """Convert pandas/NumPy missing values to JSON null (PostgreSQL JSONB rejects NaN)."""
    clean = {}
    for key, value in row.items():
        if value is None:
            clean[str(key)] = None
            continue
        try:
            missing = pd.isna(value)
            if isinstance(missing, (bool, int)) and missing:
                clean[str(key)] = None
                continue
        except (TypeError, ValueError):
            pass
        if isinstance(value, (datetime, pd.Timestamp)):
            clean[str(key)] = value.isoformat()
        elif hasattr(value, "item"):
            clean[str(key)] = value.item()
        else:
            clean[str(key)] = value
    return json.loads(json.dumps(clean, default=str, allow_nan=False))

def register_pending_upload(manual_df, tickets_df):
    """Latest task replaces previous pending task per patient AND task group."""
    tasks = load_setting(PENDING_KEY, {})
    frames = [manual_df]
    if tickets_df is not None and not tickets_df.empty:
        frames.append(tickets_df)
    for frame in frames:
        for row in frame.to_dict("records"):
            key = _task_key(row)
            if not key:
                continue
            version = _task_version(row)
            old = tasks.get(key)
            if old and old.get("version") == version:
                # Same task: retain completion; update patient details.
                done = bool(old.get("done"))
            else:
                done = False
            tasks[key] = {"version": version, "done": done, "row": _json_row(row)}
    save_setting(PENDING_KEY, tasks)

def mark_pending_task_done(row):
    key = _task_key(row)
    if not key:
        return
    tasks = load_setting(PENDING_KEY, {})
    if key in tasks:
        tasks[key]["done"] = True
        save_setting(PENDING_KEY, tasks)

def merge_pending_tasks(manual_df, tickets_df):
    """Keep current manual queue and latest unfinished AI/ticket tasks across days."""
    tasks = load_setting(PENDING_KEY, {})
    current = [manual_df]
    if tickets_df is not None and not tickets_df.empty:
        current.append(tickets_df)
    combined = pd.concat(current, ignore_index=True, sort=False)
    # AI selected and Tickets are rendered from persistent task registry only.
    ordinary = combined[combined.apply(lambda r: not bool(_task_key(r)), axis=1)].copy()
    pending = [v["row"] for v in tasks.values() if not v.get("done") and v.get("row")]
    if pending:
        ordinary = pd.concat([ordinary, pd.DataFrame(pending)], ignore_index=True, sort=False)
    return ordinary.fillna("")

def _date_only(value):
    try:
        d = pd.to_datetime(value, errors="coerce")
        return d.date() if pd.notna(d) else None
    except (ValueError, TypeError):
        return None

def queue_priority(row):
    from datetime import timedelta
    today = today_ist()
    action = str(row.get("clean_action", "")).upper()
    source = str(row.get("source_tab", ""))
    panel_date = _date_only(row.get("clean_scheduled_dt"))
    ticket_date = _date_only(row.get("requested_session_date_clean"))
    ai_date = _date_only(row.get("ai_selected_slot_date") or row.get("ai_selected_date_display"))
    if source == "Manual Calling List" and "AI SELECTED" not in action and panel_date == today + timedelta(days=1):
        return 1, "Tomorrow Panel"
    if source == "Tickets" and ticket_date == today:
        return 2, "Ticket Today"
    if source == "Tickets" and ticket_date == today + timedelta(days=1):
        return 3, "Ticket Tomorrow"
    if "AI SELECTED" in action and ai_date == today:
        return 4, "AI Slot Today"
    if "AI SELECTED" in action and ai_date == today + timedelta(days=1):
        return 5, "AI Slot Tomorrow"
    if source == "Manual Calling List" and "AI SELECTED" not in action and panel_date == today + timedelta(days=2):
        return 6, "Panel Day After Tomorrow"
    if source == "Tickets":
        return 7, "Remaining Tickets"
    if "AI SELECTED" in action:
        return 8, "Remaining AI Slots"
    return 9, "Other Manual Calls"

def load_latest_upload_metadata():
    """Shared PostgreSQL metadata visible across browsers, even on later days."""
    with pg_connect() as conn:
        row = conn.execute("""SELECT file_name, uploaded_at
                              FROM public.ct_shared_workbook WHERE id=1""").fetchone()
    return row

def load_shared_workbook(db_path=None):
    with pg_connect() as conn:
        row = conn.execute("""SELECT file_name,sheet_name,uploaded_at,file_bytes
                             FROM public.ct_shared_workbook WHERE id=1""").fetchone()
    if not row or not row["file_bytes"]:
        return None
    # Prevent yesterday's workbook from being treated as today's new queue.
    uploaded = row["uploaded_at"]
    if uploaded and uploaded.astimezone(IST).date() != today_ist():
        return None
    raw = bytes(row["file_bytes"])
    df, duplicates, sheets = load_excel_data(raw, sheet_name=row["sheet_name"])
    ai_df = load_ai_calling_data(raw)
    special_df = load_special_requests(raw)
    return {"special_df": special_df, "ai_df": ai_df, "ai_upload_date": uploaded.astimezone(IST).date(),
            "file_name":row["file_name"],"sheet_name":row["sheet_name"],
            "uploaded_at":str(uploaded),"df":df,"duplicates_df":duplicates,
            "tickets_df":load_tickets_data(raw),"sheets":sheets}

# --- Export Helpers ---
def build_excel_export(
    df: pd.DataFrame, callers_df: pd.DataFrame, duplicates_df: pd.DataFrame
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="All_Assigned_Calls", index=False)

        summary_rows = []
        for r in callers_df.itertuples():
            c_name = r.caller
            sub = df[df["assigned_caller"] == c_name]
            done_cnt = int(sub["call_outcome"].isin(DONE_OUTCOMES).sum())
            pend_cnt = int((sub["call_outcome"] == "Pending").sum())
            summary_rows.append(
                {
                    "Caller": c_name,
                    "Availability": r.availability,
                    "Primary_Lang": r.primary,
                    "Secondary_1": r.secondary_1,
                    "Tertiary": r.tertiary,
                    "Quaternary": r.quaternary,
                    "Total_Assigned": len(sub),
                    "Done": done_cnt,
                    "Pending": pend_cnt,
                }
            )
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Caller_Summary", index=False)

        if not duplicates_df.empty:
            duplicates_df.to_excel(writer, sheet_name="Duplicate_IDs", index=False)

    output.seek(0)
    return output.getvalue()


def build_caller_zip_export(df: pd.DataFrame) -> bytes:
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for caller_name, grp in df.groupby("assigned_caller"):
            safe_name = "".join(c if c.isalnum() or c in {"_", "-"} else "_" for c in str(caller_name))
            sheet_buf = io.BytesIO()
            with pd.ExcelWriter(sheet_buf, engine="openpyxl") as writer:
                grp.to_excel(writer, sheet_name=safe_name[:31] or "Queue", index=False)
            sheet_buf.seek(0)
            zf.writestr(f"{safe_name}_queue.xlsx", sheet_buf.getvalue())
    zip_buf.seek(0)
    return zip_buf.getvalue()



MASTER_DATA_COLUMNS: List[str] = [
    "Date",
    "Reporting_Date",
    "Identifier",
    "Patient_Name",
    "Language",
    "Assigned_Caller",
    "Final_Action",
    "Call_Outcome",
    "Comment",
    "Next_Call_Date",
    "Reassigned_From",
]


def load_master_data_file(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    lower_name = (file_name or "").lower()
    if lower_name.endswith(".csv"):
        mdf = pd.read_csv(io.BytesIO(file_bytes))
    else:
        excel_file = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
        sheet = "Master_Data" if "Master_Data" in excel_file.sheet_names else excel_file.sheet_names[0]
        mdf = pd.read_excel(excel_file, sheet_name=sheet)

    for col in MASTER_DATA_COLUMNS:
        if col not in mdf.columns:
            mdf[col] = ""
    return mdf


def build_appended_master_df(assigned_df, existing_master_df=None):
    with pg_connect() as conn:
        rows = conn.execute("""SELECT call_date AS "Date", patient_identifier AS "Identifier",
            assigned_caller AS "Assigned_Caller", call_outcome AS "Call_Outcome",
            comment AS "Comment", called_to AS "Called_To", next_call_date AS "Next_Call_Date",
            reassigned_from AS "Reassigned_From", updated_at AS "Updated_At"
            FROM public.ct_call_logs ORDER BY call_date DESC, patient_identifier""").fetchall()
    return pd.DataFrame(rows, columns=["Date","Identifier","Assigned_Caller","Call_Outcome",
             "Comment","Called_To","Next_Call_Date","Reassigned_From","Updated_At"]).fillna("")

def get_past_history_for_identifier(identifier, master_df=None):
    with pg_connect() as conn:
        rows = conn.execute("""SELECT call_date AS "Date", assigned_caller AS "Assigned_Caller",
            call_outcome AS "Call_Outcome", comment AS "Comment", called_to AS "Called_To",
            next_call_date AS "Next_Call_Date"
            FROM public.ct_call_logs WHERE patient_identifier=%s AND call_date < %s
            ORDER BY call_date DESC""", (norm_id(identifier), today_ist())).fetchall()
    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=["Date","Assigned_Caller","Call_Outcome","Comment","Called_To","Next_Call_Date"])
    return df.fillna("")

def build_master_excel_bytes(master_df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    export_df = master_df.copy()
    # Excel cannot store timezone-aware datetime values (PostgreSQL TIMESTAMPTZ).
    for col in export_df.columns:
        if isinstance(export_df[col].dtype, pd.DatetimeTZDtype):
            export_df[col] = export_df[col].dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
        elif export_df[col].dtype == "object":
            export_df[col] = export_df[col].map(
                lambda v: v.astimezone(IST).replace(tzinfo=None)
                if isinstance(v, datetime) and v.tzinfo is not None else v
            )
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Master_Data", index=False)
    output.seek(0)
    return output.getvalue()




# ==============================================================================
# STREAMLIT UI
# ==============================================================================

import pandas as pd
import plotly.express as px
import streamlit as st


st.set_page_config(
    page_title="Daily CT Call Assignment & Tracker",
    page_icon="🩺",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .stApp {
        background-color: #F6F9FB;
        color: #1E293B;
    }
    .hero-banner {
        background: linear-gradient(120deg, #0F4C5C 0%, #16697A 60%, #1B9AAA 100%);
        color: #FFFFFF;
        padding: 1.25rem 1.6rem;
        border-radius: 14px;
        box-shadow: 0 6px 20px rgba(15, 76, 92, 0.14);
        margin-bottom: 1.1rem;
    }
    .hero-title {
        font-size: 1.55rem;
        font-weight: 700;
        margin: 0;
        letter-spacing: -0.01em;
    }
    .hero-sub {
        font-size: 0.9rem;
        opacity: 0.92;
        margin-top: 0.25rem;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 4px solid #0F4C5C;
        border-radius: 12px;
        padding: 0.85rem 1rem;
        box-shadow: 0 2px 8px rgba(15, 76, 92, 0.05);
    }
    .kpi-card.teal { border-top-color: #1B9AAA; }
    .kpi-card.amber { border-top-color: #D97706; }
    .kpi-card.rose { border-top-color: #DC2626; }
    .kpi-card.emerald { border-top-color: #059669; }
    .kpi-label {
        font-size: 0.76rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #64748B;
    }
    .kpi-value {
        font-size: 1.5rem;
        font-weight: 700;
        color: #0F172A;
        margin-top: 0.15rem;
    }
    .action-badge {
        display: inline-block;
        padding: 0.2rem 0.6rem;
        border-radius: 999px;
        font-size: 0.76rem;
        font-weight: 600;
        margin-right: 0.35rem;
    }
    .badge-manual { background: #E0F2FE; color: #0369A1; }
    .badge-ai { background: #EEF2FF; color: #4338CA; }
    .badge-postpone { background: #FEF3C7; color: #B45309; }
    .badge-keep { background: #DCFCE7; color: #15803D; }
    .badge-cancel { background: #FEE2E2; color: #B91C1C; }
    .detail-box {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 12px;
        padding: 1rem 1.2rem;
        box-shadow: 0 2px 10px rgba(15, 76, 92, 0.06);
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

DB_PATH = "call_tracker.db"
init_db(DB_PATH)


def render_action_badge(action_text: str) -> str:
    act = (action_text or "").upper()
    if "MANUAL CALL" in act:
        cls = "badge-manual"
    elif "AI SELECTED" in act:
        cls = "badge-ai"
    elif "POSTPONE" in act:
        cls = "badge-postpone"
    elif "KEEP" in act:
        cls = "badge-keep"
    elif "CANCEL" in act:
        cls = "badge-cancel"
    else:
        cls = "badge-manual"
    return f"<span class=\x27action-badge {cls}\x27>{action_text}</span>"


def _init_state() -> None:
    if st.session_state.get("active_day") != str(today_ist()):
        for key in ("raw_loaded_df", "tickets_loaded_df", "assigned_df", "file_sig", "shared_file_name", "shared_uploaded_at", "ai_calling_df", "ai_upload_date"):
            st.session_state.pop(key, None)
        st.session_state["active_day"] = str(today_ist())
    if "callers_df" not in st.session_state:
        saved_callers = load_setting("callers_master", DEFAULT_CALLERS, DB_PATH)
        st.session_state["callers_df"] = pd.DataFrame(saved_callers)
    if "lang_aliases" not in st.session_state:
        saved_aliases = load_setting("lang_aliases", DEFAULT_LANGUAGE_ALIASES, DB_PATH)
        st.session_state["lang_aliases"] = saved_aliases
    if "manual_overrides" not in st.session_state:
        st.session_state["manual_overrides"] = load_setting("manual_overrides", {}, DB_PATH)
    if "assigned_df" not in st.session_state:
        st.session_state["assigned_df"] = None
    if "duplicates_df" not in st.session_state:
        st.session_state["duplicates_df"] = pd.DataFrame()
    if "available_sheets" not in st.session_state:
        st.session_state["available_sheets"] = []
    if "file_sig" not in st.session_state:
        st.session_state["file_sig"] = None
    if st.session_state.get("raw_loaded_df") is None or "tickets_loaded_df" not in st.session_state:
        shared = load_shared_workbook(DB_PATH)
        if shared is not None and not shared["df"].empty:
            st.session_state["raw_loaded_df"] = shared["df"]
            st.session_state["tickets_loaded_df"] = shared.get("tickets_df", pd.DataFrame())
            st.session_state["duplicates_df"] = shared["duplicates_df"]
            st.session_state["available_sheets"] = shared["sheets"]
            st.session_state["special_requests_df"] = shared.get("special_df", pd.DataFrame())
            st.session_state["ai_calling_df"] = shared.get("ai_df", pd.DataFrame())
            st.session_state["ai_upload_date"] = shared.get("ai_upload_date", today_ist())
            st.session_state["shared_file_name"] = shared["file_name"]
            st.session_state["shared_uploaded_at"] = shared["uploaded_at"]
            _run_assignment(force_fresh=False)
    if "ai_calling_df" not in st.session_state:
        st.session_state["ai_calling_df"] = pd.DataFrame()
    if "ai_upload_date" not in st.session_state:
        st.session_state["ai_upload_date"] = today_ist()
    if "master_data_df" not in st.session_state:
        st.session_state["master_data_df"] = None
    if "master_file_sig" not in st.session_state:
        st.session_state["master_file_sig"] = None


def _merge_saved_logs(df: pd.DataFrame) -> pd.DataFrame:
    logs = load_call_logs(DB_PATH)
    out = df.copy()
    outcomes = []
    comments = []
    called_to_values = []
    next_dates = []
    saved_callers = []
    saved_reassigned = []

    for r in out.itertuples():
        uid = r.row_uid
        rec = logs.get(norm_id(r.clean_identifier))
        if rec:
            outcomes.append(rec.get("call_outcome") or "Pending")
            comments.append(rec.get("comment") or "")
            called_to_values.append(rec.get("called_to") or "")
            next_dates.append(rec.get("next_call_date") or "")
            saved_callers.append(rec.get("assigned_caller") or "")
            saved_reassigned.append(rec.get("reassigned_from") or "")
        else:
            outcomes.append("Pending")
            comments.append("")
            called_to_values.append("")
            next_dates.append("")
            saved_callers.append("")
            saved_reassigned.append("")

    out["call_outcome"] = outcomes
    out["comment"] = comments
    out["called_to"] = called_to_values
    out["next_call_date"] = next_dates
    out["saved_caller"] = saved_callers
    out["saved_reassigned_from"] = saved_reassigned
    return out


def _run_assignment(force_fresh: bool = False) -> None:
    base_df = st.session_state.get("raw_loaded_df")
    if base_df is None or base_df.empty:
        return

    callers_df = st.session_state["callers_df"]
    aliases = st.session_state["lang_aliases"]
    overrides = st.session_state["manual_overrides"]

    merged = _merge_saved_logs(base_df)
    saved_reassignments = load_setting("reassignments_" + str(today_ist()), {}, DB_PATH)
    existing_map: dict[str, str] = {}
    locked_uids: set[str] = set()

    if not force_fresh:
        for r in merged.itertuples():
            has_log = (r.call_outcome != "Pending") or bool(str(r.comment).strip())
            caller_cand = r.saved_caller or (
                str(st.session_state["assigned_df"].loc[r.Index, "assigned_caller"])
                if st.session_state.get("assigned_df") is not None and r.Index in st.session_state["assigned_df"].index
                else ""
            )
            if caller_cand:
                existing_map[r.row_uid] = caller_cand
            if has_log and caller_cand:
                locked_uids.add(r.row_uid)

    # Apply identifier-level preferred caller overrides if provided
    if "clean_preferred_caller" not in merged.columns:
        merged["clean_preferred_caller"] = ""
    for idx in merged.index:
        cid = str(merged.at[idx, "clean_identifier"] or "")
        if cid and cid in overrides:
            merged.at[idx, "clean_preferred_caller"] = overrides[cid]

    tickets_base_df = st.session_state.get("tickets_loaded_df")
    if (tickets_base_df is None or tickets_base_df.empty) and st.session_state.get("assigned_df") is not None:
        prev_adf = st.session_state["assigned_df"]
        if "source_tab" in prev_adf.columns and (prev_adf["source_tab"] == "Tickets").any():
            tickets_base_df = prev_adf[prev_adf["source_tab"] == "Tickets"].copy()
            st.session_state["tickets_loaded_df"] = tickets_base_df
    combined_input = merge_pending_tasks(merged, tickets_base_df)
    # Merge today's logs for carried-forward rows as well.
    combined_input = _merge_saved_logs(combined_input)

    assigned_df, unknown_lang_map = assign_calls_balanced(
        df=combined_input,
        callers_df=callers_df,
        aliases=aliases,
        manual_overrides=overrides,
        existing_assignments=existing_map,
        locked_row_uids=locked_uids,
    )

    # Recompute UI grouping for carried-forward records with older stored values.
    assigned_df["action_filter_group"] = assigned_df["clean_action"].fillna("UNSPECIFIED").astype(str).apply(
        lambda x: "MANUAL CALL" if x in {"KEEP", "MANUAL CALL"} else
        ("AI SELECTED - NOT IN PANEL" if x.startswith("AI SELECTED - NOT IN PANEL") else x)
    )

    # Persisted reassignment overrides always win over a fresh balance.
    for idx in assigned_df.index:
        uid = str(assigned_df.at[idx, "row_uid"])
        saved = saved_reassignments.get(uid)
        if saved:
            assigned_df.at[idx, "assigned_caller"] = saved["to"]
            assigned_df.at[idx, "reassigned_from"] = saved["from"]
            assigned_df.at[idx, "assignment_basis"] = "Saved Half-Day Reassignment"
    # Restore reassigned_from if already present in DB
    for idx in assigned_df.index:
        prev_r = str(assigned_df.at[idx, "saved_reassigned_from"] or "").strip()
        if prev_r and not str(assigned_df.at[idx, "reassigned_from"] or "").strip():
            assigned_df.at[idx, "reassigned_from"] = prev_r

    assigned_df["assignment_status"] = assigned_df["reassigned_from"].fillna("").astype(str).apply(lambda x: "REASSIGNED" if x.strip() else "ORIGINAL")
    st.session_state["assigned_df"] = assigned_df
    st.session_state["unknown_lang_map"] = unknown_lang_map


_init_state()

# Top Hero Header
st.markdown(
    """
    <div class="hero-banner">
        <div class="hero-title">Daily CT Call Assignment & Live Tracker</div>
        <div class="hero-sub">Healthcare Calling Ops • Language-Balanced Routing • Half-Day Leave Reassignment • Live Outcome Logging</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# Sidebar quick summary & reset
with st.sidebar:
    st.markdown("### Ops Control")
    # Read directly from PostgreSQL, not browser-specific session state.
    latest_upload = load_latest_upload_metadata()
    if latest_upload:
        uploaded_time = latest_upload["uploaded_at"]
        upload_label = (uploaded_time.astimezone(IST).strftime("%d-%b-%Y %I:%M %p IST")
                        if uploaded_time else "Unknown")
        st.success(f"**Last Uploaded File (Shared):** {latest_upload['file_name']}\n\n**Uploaded At:** {upload_label}")
    else:
        st.info("No shared workbook uploaded yet.")
    assigned_now = st.session_state.get("assigned_df")
    if assigned_now is not None and not assigned_now.empty:
        current_date_str = datetime.now().strftime("%d-%b-%Y")
        st.info(f"**Current Date:** {current_date_str}")
        st.caption(f"Total Rows Loaded: **{len(assigned_now)}** | Unique IDs: **{assigned_now['clean_identifier'].nunique()}**")
    else:
        st.caption("Upload `Daily CT Uploa.xlsx` in **Tab 1** to begin.")

    st.markdown("---")
    st.markdown("**Legend (`final_action`)**")
    st.markdown(
        f"{render_action_badge('MANUAL CALL')} {render_action_badge('AI SELECTED')} "
        f"{render_action_badge('POSTPONE')} {render_action_badge('KEEP')} {render_action_badge('CANCEL')}",
        unsafe_allow_html=True,
    )
    with st.expander("Final Action Rules & Meanings"):
        st.markdown("**MANUAL CALL / KEEP / TICKET CALL:** Manual Call Required")
        st.markdown("**POSTPONE / CANCEL:** Verification Needed")
        st.markdown("**AI SELECTED:** Booking Verification Needed")
        st.markdown("**CANCEL Rule 1:** AI Picked = 0 AND Manual Attempts >= 3")
        st.markdown("**CANCEL Rule 2:** AI Attempts >= 5 AND Manual Attempts >= 1")

tabs = st.tabs(
    [
        "1. Upload & Caller Setup",
        "2. Today's Assignment",
        "3. Caller Queues",
        "4. Half-Day Leave & Reassignment",
        "5. Load & Duplicates",
        "6. Export Report",
        "7. Today's AI Calling List",
        "8. CANCEL Verification",
    ]
)

# ==============================================================================
# TAB 1: UPLOAD & CALLER SETUP
# ==============================================================================
with tabs[0]:
    col_up, col_cfg = st.columns([1.15, 1.35], gap="large")

    with col_up:
        st.subheader("1. Upload Daily Calling Workbook")
        if latest_upload:
            st.caption("Shared across all browsers. Last uploaded file is shown above in Ops Control.")
        if st.session_state.get("shared_file_name"):
            st.info(
                f"**Last Uploaded File:** `{st.session_state['shared_file_name']}`  |  "
                f"**Last Upload Time:** `{st.session_state.get('shared_uploaded_at', '')}`"
            )
        uploaded_file = st.file_uploader(
            "Upload Excel (.xlsx) containing Manual Calling List, Tickets and Daily AI Calling List",
            type=["xlsx"],
            key="ct_excel_uploader",
        )
        if uploaded_file is not None:
            file_bytes = uploaded_file.getvalue()
            import hashlib
            sig = (uploaded_file.name, hashlib.sha256(file_bytes).hexdigest())
            if st.session_state["file_sig"] != sig:
                active_sh = "Manual Calling List"
                df_loaded, dups_loaded, sheets_list = load_excel_data(file_bytes, sheet_name=active_sh)
                t_loaded = load_tickets_data(file_bytes)
                ai_loaded = load_ai_calling_data(file_bytes)
                st.session_state["special_requests_df"] = load_special_requests(file_bytes)
                st.session_state["ai_calling_df"] = ai_loaded
                st.session_state["ai_upload_date"] = today_ist()
                st.session_state["raw_loaded_df"] = df_loaded
                st.session_state["tickets_loaded_df"] = t_loaded
                st.session_state["duplicates_df"] = dups_loaded
                st.session_state["available_sheets"] = sheets_list
                st.session_state["file_sig"] = sig
                st.session_state["shared_file_name"] = uploaded_file.name
                st.session_state["shared_uploaded_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                save_shared_workbook(
                    df=df_loaded,
                    duplicates_df=dups_loaded,
                    sheets=sheets_list,
                    file_name=uploaded_file.name,
                    sheet_name=active_sh,
                    tickets_df=t_loaded,
                    file_bytes=file_bytes,
                    db_path=DB_PATH,
                )
                register_pending_upload(df_loaded, t_loaded)
                _run_assignment(force_fresh=False)
                st.success(f"Loaded & shared `{uploaded_file.name}` (Manual: {len(df_loaded)} rows, Tickets: {len(t_loaded)} rows) for all users.")

            if st.session_state["available_sheets"]:
                chosen_sheet = st.selectbox(
                    "Active Sheet",
                    options=["Manual Calling List"],
                    index=(
                        st.session_state["available_sheets"].index("Manual Calling List")
                        if "Manual Calling List" in st.session_state["available_sheets"]
                        else 0
                    ),
                )
                if st.button("Reload Selected Sheet & Re-Balance"):
                    df_loaded, dups_loaded, sheets_now = load_excel_data(file_bytes, sheet_name=chosen_sheet)
                    t_loaded = load_tickets_data(file_bytes)
                    ai_loaded = load_ai_calling_data(file_bytes)
                    st.session_state["special_requests_df"] = load_special_requests(file_bytes)
                    st.session_state["ai_calling_df"] = ai_loaded
                    st.session_state["ai_upload_date"] = today_ist()
                    st.session_state["raw_loaded_df"] = df_loaded
                    st.session_state["tickets_loaded_df"] = t_loaded
                    st.session_state["duplicates_df"] = dups_loaded
                    st.session_state["available_sheets"] = sheets_now
                    st.session_state["shared_file_name"] = uploaded_file.name
                    st.session_state["shared_uploaded_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_shared_workbook(
                        df=df_loaded,
                        duplicates_df=dups_loaded,
                        sheets=sheets_now,
                        file_name=uploaded_file.name,
                        sheet_name=chosen_sheet,
                        tickets_df=t_loaded,
                        file_bytes=file_bytes,
                        db_path=DB_PATH,
                    )
                    register_pending_upload(df_loaded, t_loaded)
                    _run_assignment(force_fresh=True)
                    st.rerun()

        st.markdown("---")
        st.subheader("Separate Ticket File Upload")
        st.caption("Upload a Tickets Excel (.xlsx) or CSV separately. It will not replace the Daily CT workbook. Latest ticket per patient is kept pending until a valid outcome is saved.")
        ticket_upload = st.file_uploader("Upload Tickets (.xlsx / .csv)", type=["xlsx", "csv"], key="separate_ticket_uploader")
        if ticket_upload is not None:
            import hashlib
            ticket_bytes = ticket_upload.getvalue()
            ticket_sig = hashlib.sha256(ticket_bytes).hexdigest()
            if st.button("Import Ticket File", type="primary", key="import_separate_tickets"):
                try:
                    ticket_frame = load_tickets_data(ticket_bytes)
                    if ticket_frame.empty:
                        st.error("No ticket rows found. Check the ticket file columns.")
                    elif not ticket_frame["clean_identifier"].astype(str).str.strip().ne("").any():
                        st.error("Patient ID column missing or empty in ticket file.")
                    else:
                        register_pending_upload(pd.DataFrame(), ticket_frame)
                        st.session_state["separate_ticket_sig"] = ticket_sig
                        st.session_state["separate_ticket_file"] = ticket_upload.name
                        if st.session_state.get("raw_loaded_df") is not None:
                            _run_assignment(force_fresh=False)
                        st.success(f"Imported {len(ticket_frame)} ticket rows from {ticket_upload.name}. Pending tickets are shared in PostgreSQL.")
                        st.rerun()
                except (ValueError, KeyError, UnicodeError) as exc:
                    st.error(f"Ticket file could not be read: {exc}")
        if st.session_state.get("separate_ticket_file"):
            st.caption(f"Last separate ticket file imported in this session: {st.session_state['separate_ticket_file']}")

        st.markdown("---")
        st.subheader("2. Language Fallback / Alias & Ask Option")
        st.caption("Default rule maps `PUNJABI` & `OTHERS:PUNJABI` → `HINDI`. Add custom mappings below:")

        aliases_df = pd.DataFrame(
            [{"Patient Language": k, "Maps To": v} for k, v in st.session_state["lang_aliases"].items()]
        )
        edited_aliases = st.data_editor(
            aliases_df,
            num_rows="dynamic",
            width="stretch",
            key="alias_editor",
        )
        if st.button("Save Language Mappings"):
            new_map = {}
            for r in edited_aliases.itertuples():
                src = norm_lang(getattr(r, "_1", ""))
                dst = norm_lang(getattr(r, "_2", ""))
                if src != "UNKNOWN" and dst != "UNKNOWN":
                    new_map[src] = dst
            st.session_state["lang_aliases"] = new_map
            save_setting("lang_aliases", new_map, DB_PATH)
            _run_assignment(force_fresh=False)
            st.success("Language mappings saved.")
            st.rerun()

        # Ask / Assign option for unmapped or unknown languages
        unk_map: dict = st.session_state.get("unknown_lang_map", {})
        if unk_map:
            st.warning("Unmatched / Unknown Languages Detected — Choose Caller ('Ask'):")
            active_caller_names = [
                str(r.caller)
                for r in st.session_state["callers_df"].itertuples()
                if is_caller_active(str(r.availability))
            ]
            for lang_key, id_list in unk_map.items():
                pick = st.selectbox(
                    f"Language `{lang_key}` ({len(id_list)} IDs: {', '.join(id_list[:4])}{'...' if len(id_list)>4 else ''}) → Assign to:",
                    options=["-- Keep Unassigned --"] + active_caller_names,
                    key=f"ask_lang_{lang_key}",
                )
                if pick != "-- Keep Unassigned --":
                    st.session_state["manual_overrides"][lang_key] = pick
            if st.button("Apply Language Ask Assignments"):
                save_setting("manual_overrides", st.session_state["manual_overrides"], DB_PATH)
                _run_assignment(force_fresh=False)
                st.rerun()

    with col_cfg:
        st.subheader("3. Caller Master & Availability")
        st.caption("Edit Primary / Secondary 1 / Tertiary / Quaternary languages and set caller availability.")

        edited_callers = st.data_editor(
            st.session_state["callers_df"],
            num_rows="dynamic",
            width="stretch",
            column_config={
                "caller": st.column_config.TextColumn("Caller", required=True),
                "primary": st.column_config.SelectboxColumn("Primary", options=LANGUAGE_OPTIONS, required=True),
                "secondary_1": st.column_config.SelectboxColumn("Secondary 1", options=LANGUAGE_OPTIONS),
                "tertiary": st.column_config.SelectboxColumn("Tertiary", options=LANGUAGE_OPTIONS),
                "quaternary": st.column_config.SelectboxColumn("Quaternary", options=LANGUAGE_OPTIONS),
                "availability": st.column_config.SelectboxColumn(
                    "Availability",
                    options=AVAILABILITY_STATUSES,
                    required=True,
                ),
            },
            key="callers_master_editor",
        )
        c_btn1, c_btn2 = st.columns(2)
        with c_btn1:
            if st.button("Save Callers & Run Balanced Assignment", type="primary"):
                cleaned_c = edited_callers.copy()
                cleaned_c["caller"] = cleaned_c["caller"].apply(norm_text)
                cleaned_c = cleaned_c[cleaned_c["caller"] != ""].reset_index(drop=True)
                for col in ["primary", "secondary_1", "tertiary", "quaternary"]:
                    cleaned_c[col] = cleaned_c[col].apply(
                        lambda x: norm_text(x).upper() or "NONE"
                    )
                st.session_state["callers_df"] = cleaned_c
                save_setting("callers_master", cleaned_c.to_dict(orient="records"), DB_PATH)
                _run_assignment(force_fresh=False)
                st.success("Callers saved and load-balanced assignment updated!")
                st.rerun()
        with c_btn2:
            if st.button("Reset Default 6 Callers"):
                default_df = pd.DataFrame(DEFAULT_CALLERS)
                st.session_state["callers_df"] = default_df
                save_setting("callers_master", DEFAULT_CALLERS, DB_PATH)
                _run_assignment(force_fresh=False)
                st.rerun()

        st.markdown("---")
        st.subheader("4. Preferred Caller (ADD ON)")
        st.caption(
            "Agar sheet mein `preferred_caller` column hai ya yahan `IDENTIFIER,CALLER` (one per line) dena hai, "
            "toh wahi caller assign hoga (agar active hai)."
        )
        pref_text_default = "\n".join(
            f"{k},{v}" for k, v in st.session_state["manual_overrides"].items()
            if k not in st.session_state["lang_aliases"]
        )
        pref_text = st.text_area(
            "Preferred Caller Overrides (`ID,CallerName`)",
            value=pref_text_default,
            height=90,
            placeholder="P43893,Likhitha\nP64375,Anmol",
            key="preferred_caller_addon_input",
        )
        if st.button("Apply Preferred Caller Add-On"):
            updated_ov = {
                k: v for k, v in st.session_state["manual_overrides"].items()
                if k in st.session_state["lang_aliases"]
            }
            for line in pref_text.splitlines():
                if "," in line:
                    pid, pcaller = [x.strip() for x in line.split(",", 1)]
                    if pid and pcaller:
                        updated_ov[norm_id(pid)] = pcaller
            st.session_state["manual_overrides"] = updated_ov
            save_setting("manual_overrides", updated_ov, DB_PATH)
            _run_assignment(force_fresh=False)
            st.success("Preferred Caller Add-On applied!")
            st.rerun()


# ==============================================================================
# TAB 2: TODAY'S ASSIGNMENT OVERVIEW
# ==============================================================================
with tabs[1]:
    adf = st.session_state.get("assigned_df")
    if adf is not None and not adf.empty:
        adf = adf.copy()
        adf["action_filter_group"] = adf["clean_action"].fillna("UNSPECIFIED").astype(str).apply(
            lambda x: "MANUAL CALL" if x in {"KEEP", "MANUAL CALL"} else ("AI SELECTED - NOT IN PANEL" if x.startswith("AI SELECTED - NOT IN PANEL") else x)
        )
    if adf is not None and not adf.empty and "assignment_status" not in adf.columns:
        adf = adf.copy()
        adf["assignment_status"] = adf.get("reassigned_from", pd.Series("", index=adf.index)).fillna("").astype(str).apply(lambda x: "REASSIGNED" if x.strip() else "ORIGINAL")
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        total_rows = len(adf)
        unique_ids = int(adf["clean_identifier"].nunique())
        # Manual calling is the entire Manual Calling List, including KEEP,
        # POSTPONE and CANCEL. Tickets and AI-selected remain separately identifiable.
        manual_mask = adf["source_tab"].eq("Manual Calling List")
        manual_cnt = int((manual_mask & adf["clean_action"].str.contains("MANUAL CALL|KEEP", regex=True, na=False) & ~adf["clean_action"].str.contains("AI SELECTED", na=False)).sum())
        postpone_mask = manual_mask & adf["clean_action"].str.contains("POSTPONE", na=False)
        postpone_cnt = int(postpone_mask.sum())
        ai_cnt = int((manual_mask & adf["clean_action"].str.contains("AI SELECTED", na=False)).sum())
        cancel_cnt = int((manual_mask & adf["clean_action"].eq("CANCEL")).sum())
        done_cnt = int(adf["call_outcome"].isin(DONE_OUTCOMES).sum())

        tickets_cnt = int((adf["source_tab"] == "Tickets").sum()) if "source_tab" in adf.columns else 0

        k1, k2, k3, k4 = st.columns(4)
        k5, k6, k7, k8 = st.columns(4)
        k1.markdown(f"<div class='kpi-card'><div class='kpi-label'>Total Rows</div><div class='kpi-value'>{total_rows}</div></div>", unsafe_allow_html=True)
        k2.markdown(f"<div class='kpi-card teal'><div class='kpi-label'>Unique IDs</div><div class='kpi-value'>{unique_ids}</div></div>", unsafe_allow_html=True)
        k3.markdown(f"<div class='kpi-card'><div class='kpi-label'>Total Manual Call</div><div class='kpi-value'>{manual_cnt}</div></div>", unsafe_allow_html=True)
        k4.markdown(f"<div class='kpi-card teal'><div class='kpi-label'>AI Selected</div><div class='kpi-value'>{ai_cnt}</div></div>", unsafe_allow_html=True)
        k5.markdown(f"<div class='kpi-card amber'><div class='kpi-label'>CANCEL Verification</div><div class='kpi-value'>{cancel_cnt}</div></div>", unsafe_allow_html=True)
        k6.markdown(f"<div class='kpi-card rose'><div class='kpi-label'>Tickets</div><div class='kpi-value'>{tickets_cnt}</div></div>", unsafe_allow_html=True)
        k7.markdown(f"<div class='kpi-card emerald'><div class='kpi-label'>Logged / Done</div><div class='kpi-value'>{done_cnt}</div></div>", unsafe_allow_html=True)

        k8.markdown(f"<div class='kpi-card amber'><div class='kpi-label'>POSTPONE</div><div class='kpi-value'>{postpone_cnt}</div></div>", unsafe_allow_html=True)
        classified_total = manual_cnt + ai_cnt + cancel_cnt + tickets_cnt + postpone_cnt
        unmatched = total_rows - classified_total
        if unmatched == 0:
            st.success(f"✅ AUTO RECONCILIATION | {manual_cnt} Manual + {ai_cnt} AI + {cancel_cnt} CANCEL + {tickets_cnt} Tickets + {postpone_cnt} POSTPONE = {classified_total:,} / {total_rows:,} TOTAL | MATCH")
        else:
            st.warning(f"⚠️ RECONCILIATION MISMATCH | Classified {classified_total:,} vs Total {total_rows:,} | Difference: {unmatched:+,}. Check uncategorized or overlapping final_action values.")

        post_rows = adf.loc[postpone_mask].copy()
        if post_rows.empty:
            st.info("No POSTPONE patients in the current upload.")
        else:
            import html as _html
            post_rows["condition_label"] = post_rows["clean_reason"].fillna("").astype(str).str.strip().replace("", "Reason not specified")
            breakdown = post_rows.groupby("condition_label", dropna=False).agg(
                patients=("clean_identifier", "nunique"), rows=("clean_identifier", "size")
            ).sort_values("patients", ascending=False)
            condition_items = list(breakdown.iterrows())
            for offset in range(0, len(condition_items), 3):
                card_cols = st.columns(3)
                for j, (reason, stats) in enumerate(condition_items[offset:offset + 3]):
                    with card_cols[j]:
                        safe_reason = _html.escape(str(reason))
                        st.markdown(
                            f"<div class='kpi-card amber' style='min-height:155px;margin-bottom:12px'>"
                            f"<div class='kpi-label' style='font-size:0.86rem;line-height:1.5;overflow-wrap:anywhere'>{safe_reason}</div>"
                            f"<div class='kpi-value'>{int(stats['patients'])} <span style='font-size:0.8rem;color:#64748B'>patients</span></div>"
                            f"</div>", unsafe_allow_html=True)
        st.markdown("#### Calling lists")
        action_view = st.radio(
            "Choose a calling group",
            ["Total Manual Call", "CANCEL Verification"],
            horizontal=True, key="overview_action_view",
        )
        st.markdown(" ")
        f0, f1, f2, f3, f4 = st.columns([1.0, 1.1, 1.1, 1.1, 1.3])
        with f0:
            tab_src_options = sorted(adf["source_tab"].dropna().unique()) if "source_tab" in adf.columns else ["Manual Calling List"]
            tab_filter = st.multiselect(
                "Source Tab (Manual / Tickets)",
                options=tab_src_options,
                default=[],
            )
        with f1:
            caller_filter = st.multiselect(
                "Filter by Caller",
                options=sorted(adf["assigned_caller"].unique()),
                default=[],
            )
        with f2:
            action_filter = st.multiselect(
                "Filter by Final Action",
                options=sorted(adf["action_filter_group"].unique()),
                default=[],
            )
        with f3:
            lang_filter = st.multiselect(
                "Filter by Language",
                options=sorted(adf["clean_language"].unique()),
                default=[],
            )
        with f4:
            search_q = st.text_input("Search ID / Name / Phone", placeholder="e.g. P43893 or Chitira")

        view_df = adf.copy()
        if action_view == "Total Manual Call":
            view_df = view_df[view_df["source_tab"].eq("Manual Calling List") & view_df["clean_action"].isin(["MANUAL CALL", "KEEP"])]
        elif action_view == "CANCEL Verification":
            view_df = view_df[view_df["source_tab"].eq("Manual Calling List") & view_df["clean_action"].eq("CANCEL")]
        elif action_view == "TICKETS":
            view_df = view_df[view_df["source_tab"].eq("Tickets")]
        elif action_view == "AI SELECTED":
            view_df = view_df[view_df["clean_action"].str.contains("AI SELECTED", na=False)]
        elif action_view != "All":
            view_df = view_df[view_df["clean_action"].eq(action_view)]
        if tab_filter and "source_tab" in view_df.columns:
            view_df = view_df[view_df["source_tab"].isin(tab_filter)]
        if caller_filter:
            view_df = view_df[view_df["assigned_caller"].isin(caller_filter)]
        if action_filter:
            view_df = view_df[view_df["action_filter_group"].isin(action_filter)]
        if lang_filter:
            view_df = view_df[view_df["clean_language"].isin(lang_filter)]
        if search_q.strip():
            q = search_q.strip().lower()
            mask = (
                view_df["clean_identifier"].str.lower().str.contains(q, na=False)
                | view_df["clean_name"].str.lower().str.contains(q, na=False)
                | view_df["clean_phone"].str.lower().str.contains(q, na=False)
            )
            view_df = view_df[mask]

        overview_cols = [
            "source_tab",
            "assigned_caller",
            "clean_identifier",
            "clean_name",
            "clean_language",
            "requested_session_date_clean",
            "priority_clean",
            "special_instructions_clean",
            "clean_reason",
            "assignment_status",
            "reassigned_from",
            "session_slot",
            "clean_phone",
            "call_outcome",
            "called_to",
            "comment",
            "reassigned_from",
        ]
        st.caption(f"Showing {len(view_df)} rows for: {action_view}")
        st.dataframe(view_df.reindex(columns=list(dict.fromkeys(overview_cols)), fill_value=""), width="stretch", hide_index=True, height=460)


# ==============================================================================
# TAB 3: CALLER QUEUES (COMPACT TABLE + FULL PATIENT CONTEXT DETAIL VIEW)
# ==============================================================================
with tabs[2]:
    adf = st.session_state.get("assigned_df")
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        caller_tabs_list = ["All"] + [str(r.caller) for r in st.session_state["callers_df"].itertuples()]
        if "Unassigned" in adf["assigned_caller"].values:
            caller_tabs_list.append("Unassigned")

        selected_caller = st.radio(
            "Select Caller Queue",
            options=caller_tabs_list,
            horizontal=True,
            key="caller_queue_selector",
        )

        if selected_caller == "All":
            q_df = adf.copy()
        else:
            q_df = adf[adf["assigned_caller"] == selected_caller].copy()
        c_total = len(q_df)
        c_done = int(q_df["call_outcome"].isin(DONE_OUTCOMES).sum())
        c_pending = c_total - c_done

        m1, m2, m3 = st.columns(3)
        m1.metric("Total Assigned", c_total)
        m2.metric("Done / Logged", c_done)
        m3.metric("Pending", c_pending)
        if c_total > 0:
            st.progress(min(max(c_done / c_total, 0.0), 1.0), text=f"Completion: {c_done}/{c_total}")

        st.markdown("**Calling group**")
        queue_action_view = st.radio(
            "Show", ["Priority Queue", "Total Manual Call", "POSTPONE", "AI Selected", "Tickets", "CANCEL"],
            horizontal=True, key="queue_action_view"
        )
        if queue_action_view == "CANCEL":
            q_df = q_df[q_df["clean_action"].eq("CANCEL")].copy()
        elif queue_action_view == "Tickets":
            q_df = q_df[q_df["source_tab"].eq("Tickets")].copy()
        elif queue_action_view == "AI Selected":
            q_df = q_df[q_df["clean_action"].str.contains("AI SELECTED", na=False)].copy()
        elif queue_action_view == "POSTPONE":
            q_df = q_df[q_df["clean_action"].str.contains("POSTPONE", na=False)].copy()
        elif queue_action_view == "Total Manual Call":
            q_df = q_df[q_df["source_tab"].eq("Manual Calling List") &
                        q_df["clean_action"].str.contains("MANUAL CALL|KEEP", regex=True, na=False) &
                        ~q_df["clean_action"].str.contains("AI SELECTED", na=False)].copy()
        if not q_df.empty:
            priority_info = q_df.apply(queue_priority, axis=1)
            q_df["priority"] = priority_info.map(lambda x: x[0])
            q_df["priority_group"] = priority_info.map(lambda x: x[1])
            q_df = q_df.sort_values(["priority", "row_order"], kind="stable")
        if queue_action_view == "POSTPONE" and not q_df.empty:
            st.warning("POSTPONE: Verification needed. Conditions below come directly from final_action_reason.")
            reason_counts = q_df["clean_reason"].fillna("No reason provided").value_counts()
            st.dataframe(pd.DataFrame({"Condition / Rule": reason_counts.index,
                                       "Patients": reason_counts.values}),
                         hide_index=True, width="stretch")
        st.caption("Priority: Tomorrow Panel → Ticket Today → Ticket Tomorrow → AI Today → AI Tomorrow → Panel Day After Tomorrow → Remaining Tickets → Remaining AI → Other Manual")
        # Quick filter inside caller queue
        qf1, qf2 = st.columns([1.2, 2.0])
        with qf1:
            q_act_filter = st.multiselect(
                "Filter Final Action",
                options=sorted(q_df["action_filter_group"].unique()),
                default=[],
                key=f"q_act_{selected_caller}",
            )
        with qf2:
            q_search = st.text_input(
                "Search Identifier / Patient Name",
                key=f"q_search_{selected_caller}",
            )

        disp_df = q_df.copy()
        if q_act_filter:
            disp_df = disp_df[disp_df["action_filter_group"].isin(q_act_filter)]
        if q_search.strip():
            qs = q_search.strip().lower()
            disp_df = disp_df[
                disp_df["clean_identifier"].str.lower().str.contains(qs, na=False)
                | disp_df["clean_name"].str.lower().str.contains(qs, na=False)
            ]

        # Compact table with required columns + Final Action Reason + Call Outcome + Comment
        compact_cols = [
            "priority_group",
            "row_uid",
            "assigned_caller",
            "clean_identifier",
            "clean_name",
            "clean_language",
            "clean_action",
            "clean_reason",
            "session_slot",
            "clean_phone",
            "call_outcome",
            "called_to",
            "comment",
        ]
        # Reassignment summary is visible without horizontal scrolling.
        reassigned_rows = adf[adf["reassigned_from"].fillna("").astype(str).str.strip() != ""].copy()
        st.markdown("#### Reassignment Summary")
        st.metric("Reassigned Patients", int(reassigned_rows["clean_identifier"].nunique()))
        if not reassigned_rows.empty:
            summary = reassigned_rows[["clean_identifier", "clean_name", "reassigned_from", "assigned_caller"]].copy()
            summary.columns = ["Patient ID", "Patient Name", "Original Caller / History", "Current Caller"]
            st.dataframe(summary, width="stretch", hide_index=True, height=190)
        else:
            st.caption("No reassigned patients in the current calling queue.")
        st.markdown("#### Caller Queue (Compact View)")
        reassigned_only = st.checkbox("Show Reassigned Patients Only", key="reassigned_only")
        if reassigned_only:
            disp_df = disp_df[disp_df["assignment_status"] == "REASSIGNED"]
        st.dataframe(
            disp_df.reindex(columns=compact_cols, fill_value="").drop(columns=["row_uid"]),
            width="stretch",
            hide_index=True,
            height=300,
        )

        st.markdown("---")
        st.markdown("#### Update Outcome / Comment & View Complete Identifier Context")
        if disp_df.empty:
            st.caption("No matching records in current filter.")
        else:
            row_options = {
                f"{r.clean_identifier} — {r.clean_name} [{r.clean_action}] ({r.row_uid})": r.row_uid
                for r in disp_df.itertuples()
            }
            picked_label = st.selectbox(
                "Select Identifier to Log Action & Inspect Full Details",
                options=list(row_options.keys()),
                key=f"pick_row_{selected_caller}",
            )
            picked_uid = row_options[picked_label]
            rec_row = adf[adf["row_uid"] == picked_uid].iloc[0]

            left_ctx, right_form = st.columns([1.35, 1.0], gap="large")

            with left_ctx:
                st.markdown("<div class='detail-box'>", unsafe_allow_html=True)
                st.markdown(
                    f"**Identifier:** `{rec_row['clean_identifier']}` &nbsp;|&nbsp; "
                    f"**Patient:** {rec_row['clean_name']} &nbsp;|&nbsp; "
                    f"**Language:** `{rec_row['clean_language']}`",
                )
                st.markdown(
                    f"{render_action_badge(str(rec_row['clean_action']))} "
                    f"**Reason:** {rec_row['clean_reason']}",
                    unsafe_allow_html=True,
                )
                action_name = str(rec_row.get("clean_action", "")).upper()
                if "POSTPONE" in action_name or "CANCEL" in action_name:
                    st.info("Verification Needed")
                elif "AI SELECTED" in action_name:
                    st.info("Booking Verification Needed")
                else:
                    st.info("Manual Call Required")

                # Special Requests are shown directly below the final action.
                special = st.session_state.get("special_requests_df", pd.DataFrame())
                if special is not None and not special.empty:
                    matches = special[special["identifier"] == norm_id(rec_row["clean_identifier"])]
                    if not matches.empty:
                        st.warning("SPECIAL REQUEST / ESCALATION")
                        for item in matches.itertuples(index=False):
                            st.markdown(f"**Reason / Request:** {item.reason}")
                            st.markdown(f"**Resolution:** {item.resolution}")

                reassigned_from = norm_text(rec_row.get("reassigned_from", ""))
                if reassigned_from:
                    st.markdown("#### Reassignment Details")
                    st.info(f"REASSIGNED | From: {reassigned_from} | To: {rec_row['assigned_caller']}")
                else:
                    st.caption(f"Assignment: Original | Caller: {rec_row['assigned_caller']}")
                past_hist_df = get_past_history_for_identifier(
                    str(rec_row["clean_identifier"]),
                    st.session_state.get("master_data_df"),
                )
                st.markdown("**Past Outcome & Comment (From PostgreSQL Database):**")
                if not past_hist_df.empty:
                    st.dataframe(past_hist_df, width="stretch", hide_index=True, height=150)
                else:
                    st.caption("No previous-day calling history found for this patient.")

                st.markdown("---")
                # Full 25-column context grid
                all_25_dict = {col: rec_row.get(col, "") for col in EXPECTED_25_COLUMNS}
                ctx_df = pd.DataFrame(
                    [{"Field": k, "Value": "" if pd.isna(v) else str(v)} for k, v in all_25_dict.items()]
                )
                st.dataframe(ctx_df, width="stretch", hide_index=True, height=320)
                st.markdown("</div>", unsafe_allow_html=True)

            with right_form:
                st.markdown("<div class='detail-box'>", unsafe_allow_html=True)
                st.markdown("**Log Call Outcome & Comment**")
                cur_outcome = str(rec_row.get("call_outcome") or "Pending")
                out_idx = CALL_OUTCOMES.index(cur_outcome) if cur_outcome in CALL_OUTCOMES else 0
                new_outcome = st.selectbox(
                    "Call Outcome",
                    options=CALL_OUTCOMES,
                    index=out_idx,
                    key=f"outcome_{picked_uid}",
                )
                called_patient = st.checkbox("Called Patient", key=f"called_patient_{picked_uid}")
                called_caregiver = st.checkbox("Called Caregiver", key=f"called_caregiver_{picked_uid}")
                new_comment = st.text_area(
                    "Comment",
                    value=str(rec_row.get("comment") or ""),
                    height=110,
                    placeholder="Enter call notes, callback time, reschedule details, etc.",
                    key=f"comment_{picked_uid}",
                )
                next_dt_str = ""
                if new_outcome == "Callback":
                    next_dt_str = st.text_input(
                        "Next Call Date / Time",
                        value=str(rec_row.get("next_call_date") or ""),
                        placeholder="e.g. 2026-12-17 17:00",
                        key=f"nextdt_{picked_uid}",
                    )

                if st.button("Save Call Entry", type="primary", key=f"save_entry_{picked_uid}"):
                    if new_outcome == "Pending":
                        st.error("Select a call outcome other than Pending.")
                    elif not new_comment.strip():
                        st.error("Comment is mandatory.")
                    elif not (called_patient or called_caregiver):
                        st.error("Select Called Patient or Called Caregiver (at least one).")
                    else:
                        save_call_log(
                            row_uid=picked_uid,
                            identifier=str(rec_row["clean_identifier"]),
                            assigned_caller=str(rec_row["assigned_caller"]),
                            reassigned_from=str(rec_row.get("reassigned_from") or ""),
                            call_outcome=new_outcome,
                            comment=new_comment.strip(),
                            called_to="Patient & Caregiver" if called_patient and called_caregiver else ("Patient" if called_patient else "Caregiver"),
                            next_call_date=next_dt_str.strip(),
                            db_path=DB_PATH,
                        )
                        mark_pending_task_done(rec_row.to_dict())
                        _run_assignment(force_fresh=False)
                        st.success(f"Saved entry for `{rec_row['clean_identifier']}`.")
                        st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# TAB 4: HALF-DAY LEAVE & UNIFORM REASSIGNMENT
# ==============================================================================
with tabs[3]:
    adf = st.session_state.get("assigned_df")
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        st.subheader("Mid-Day / Half-Day Leave Reassignment")
        st.caption(
            "Select `Second Half Leave` or `Full Day Leave` for any caller below. "
            "Already-logged/Done rows stay untouched; remaining Pending IDs can be uniformly redistributed."
        )

        callers_cur = st.session_state["callers_df"].copy()
        avail_changed = False
        cols_av = st.columns(3)
        for idx, r in callers_cur.iterrows():
            col_slot = cols_av[idx % 3]
            with col_slot:
                st.markdown("<div class=\x27detail-box\x27 style=\x27margin-bottom:0.75rem;\x27>", unsafe_allow_html=True)
                st.markdown(f"**{r.caller}** (`{r.primary}`)")
                st_idx = (
                    AVAILABILITY_STATUSES.index(str(r.availability))
                    if str(r.availability) in AVAILABILITY_STATUSES
                    else 0
                )
                chosen_st = st.selectbox(
                    "Availability Status",
                    options=AVAILABILITY_STATUSES,
                    index=st_idx,
                    key=f"leave_st_{r.caller}",
                )
                if chosen_st != r.availability:
                    callers_cur.at[idx, "availability"] = chosen_st
                    avail_changed = True
                st.markdown("</div>", unsafe_allow_html=True)

        if avail_changed:
            st.session_state["callers_df"] = callers_cur
            save_setting("callers_master", callers_cur.to_dict(orient="records"), DB_PATH)

        pool_df, affected_callers, receivers = get_reassignment_pool(adf, callers_cur)
        st.markdown("---")
        st.markdown(f"**Affected Callers (Full/Second-Half Leave):** `{', '.join(affected_callers) if affected_callers else 'None'}`")
        st.markdown(f"**Eligible Active Receivers:** `{', '.join(receivers) if receivers else 'None'}`")
        st.markdown(f"**Remaining Pending IDs Ready to Reassign:** **{len(pool_df)}**")

        if not pool_df.empty:
            st.dataframe(
                pool_df[
                    [
                        "assigned_caller",
                        "clean_identifier",
                        "clean_name",
                        "clean_language",
                        "clean_action",
                        "clean_reason",
                        "session_slot",
                    ]
                ],
                width="stretch",
                hide_index=True,
                height=240,
            )
            if st.button("Yes, Uniformly Assign", type="primary"):
                reassigned_df, moved_cnt = apply_uniform_reassignment(adf, callers_cur)
                reassigned_df["assignment_status"] = reassigned_df["reassigned_from"].fillna("").astype(str).apply(lambda x: "REASSIGNED" if x.strip() else "ORIGINAL")
                st.session_state["assigned_df"] = reassigned_df
                saved_moves = load_setting("reassignments_" + str(today_ist()), {}, DB_PATH)
                for r in reassigned_df.itertuples():
                    if str(r.reassigned_from or "").strip() and str(r.assignment_basis).startswith("Uniform Reassignment"):
                        saved_moves[str(r.row_uid)] = {"from": str(r.reassigned_from), "to": str(r.assigned_caller)}
                save_setting("reassignments_" + str(today_ist()), saved_moves, DB_PATH)
                st.success(f"Uniformly reassigned **{moved_cnt}** pending rows across active callers!")
                st.rerun()
        else:
            st.info("No pending IDs waiting for leave reassignment right now.")


# ==============================================================================
# TAB 5: LOAD & DUPLICATES AUDIT
# ==============================================================================
with tabs[4]:
    adf = st.session_state.get("assigned_df")
    dups_df = st.session_state.get("duplicates_df", pd.DataFrame())
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        st.subheader("Caller Assignment & Language Breakdown Table")
        st.caption("Har caller ko total kitne calls assign hue, Done/Pending kitne hain, aur kaunsi language ke kitne calls aaye:")

        caller_order = [str(r.caller) for r in st.session_state["callers_df"].itertuples()]
        if "Unassigned" in adf["assigned_caller"].values:
            caller_order.append("Unassigned")

        all_langs = sorted(adf["resolved_language"].unique())

        breakdown_rows = []
        for cname in caller_order:
            sub = adf[adf["assigned_caller"] == cname]
            tot = len(sub)
            dn = int(sub["call_outcome"].isin(DONE_OUTCOMES).sum())
            pd_cnt = tot - dn
            c_info = st.session_state["callers_df"][st.session_state["callers_df"]["caller"] == cname]
            avail_txt = str(c_info.iloc[0]["availability"]) if not c_info.empty else "Active"
            lang_vc = sub["resolved_language"].value_counts().to_dict()

            row_obj = {
                "Caller": cname,
                "Availability": avail_txt,
                "Total Assigned": tot,
                "Done": dn,
                "Pending": pd_cnt,
            }
            for lg in all_langs:
                row_obj[lg] = int(lang_vc.get(lg, 0))
            row_obj["Language Mix"] = ", ".join(f"{k}: {v}" for k, v in lang_vc.items()) if lang_vc else "-"
            breakdown_rows.append(row_obj)

        breakdown_df = pd.DataFrame(breakdown_rows)
        st.dataframe(
            breakdown_df,
            width="stretch",
            hide_index=True,
            column_config={
                "Caller": st.column_config.TextColumn("Caller", width="medium"),
                "Availability": st.column_config.TextColumn("Availability", width="medium"),
                "Total Assigned": st.column_config.NumberColumn("Total Assigned", format="%d", width="small"),
                "Done": st.column_config.NumberColumn("Done", format="%d", width="small"),
                "Pending": st.column_config.NumberColumn("Pending", format="%d", width="small"),
                "Language Mix": st.column_config.TextColumn("Language Mix", width="large"),
            },
        )

        if "source_tab" in adf.columns and (adf["source_tab"] == "Tickets").any():
            t_only = adf[adf["source_tab"] == "Tickets"].copy()
            st.markdown("---")
            st.subheader("Tickets Summary — Requested Sessions Date & Caller Load")
            st.caption("Kis Requested Sessions Date ke liye kitne tickets hain aur kaunse caller ko kitne tickets assign hue:")
            t_date_vc = (
                t_only["requested_session_date_clean"]
                .replace("", "Unspecified Date")
                .value_counts()
                .reset_index()
            )
            t_date_vc.columns = ["Requested Sessions Date", "Total Tickets"]
            t_date_vc = t_date_vc.sort_values("Requested Sessions Date")

            t_caller_date = (
                t_only.assign(
                    Req_Date=t_only["requested_session_date_clean"].replace("", "Unspecified Date")
                )
                .groupby(["Req_Date", "assigned_caller"])
                .size()
                .unstack(fill_value=0)
                .reset_index()
                .rename(columns={"Req_Date": "Requested Sessions Date"})
            )

            td1, td2 = st.columns([1.0, 1.6], gap="large")
            with td1:
                st.markdown(f"**Total Ticket Rows:** **{len(t_only)}** | **Unique Dates:** **{len(t_date_vc)}**")
                st.dataframe(t_date_vc, width="stretch", hide_index=True, height=260)
            with td2:
                st.markdown("**Tickets Distribution Across Callers (By Requested Sessions Date):**")
                st.dataframe(t_caller_date, width="stretch", hide_index=True, height=260)

        st.markdown("---")
        c_chart, c_dups = st.columns([1.15, 1.15], gap="large")
        with c_chart:
            st.subheader("Caller Workload Distribution")
            load_summary = (
                adf.groupby("assigned_caller")
                .agg(
                    total=("row_uid", "count"),
                    done=("call_outcome", lambda s: int(s.isin(DONE_OUTCOMES).sum())),
                )
                .reset_index()
            )
            load_summary["pending"] = load_summary["total"] - load_summary["done"]
            fig = px.bar(
                load_summary.melt(
                    id_vars="assigned_caller",
                    value_vars=["done", "pending"],
                    var_name="Status",
                    value_name="Rows",
                ),
                x="assigned_caller",
                y="Rows",
                color="Status",
                barmode="stack",
                color_discrete_map={"done": "#1B9AAA", "pending": "#0F4C5C"},
                title="Assigned Rows per Caller (Done vs Pending)",
            )
            fig.update_layout(plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF")
            st.plotly_chart(fig, width="stretch")

        with c_dups:
            st.subheader("Duplicate Identifier Audit")
            if dups_df.empty:
                st.success("No duplicate `identifier` values found in the uploaded sheet.")
            else:
                st.warning(f"Found {dups_df['clean_identifier'].nunique()} repeated identifiers ({len(dups_df)} total rows).")
                st.dataframe(
                    dups_df[
                        [
                            "clean_identifier",
                            "clean_name",
                            "clean_language",
                            "clean_action",
                            "clean_reason",
                            "duplicate_count",
                        ]
                    ],
                    width="stretch",
                    hide_index=True,
                    height=340,
                )


# ==============================================================================
# TAB 6: EXPORT REPORT (MASTER DATA + APPEND)
# ==============================================================================
with tabs[5]:
    st.subheader("Master Data: PostgreSQL History")
    st.caption("All dates, one record per patient per day. Latest saved outcome/comment is retained.")
    master_df = build_appended_master_df(st.session_state.get("assigned_df"))
    st.metric("Saved patient-day records", len(master_df))
    st.dataframe(master_df, width="stretch", hide_index=True, height=430)
    st.download_button("Download Master Data (.xlsx)", build_master_excel_bytes(master_df),
                       file_name="CT_Master_Data.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary")

# ============================================================================
# TAB 7: READ-ONLY DAILY AI CALLING LIST
# ============================================================================
with tabs[6]:
    st.subheader("Today's AI Calling List")
    st.caption("View and download only. No caller assignment, call outcome, or comment logging.")
    ai_df = st.session_state.get("ai_calling_df", pd.DataFrame())
    if ai_df is None or ai_df.empty:
        st.info("Upload a workbook containing the 'Daily AI Calling List' worksheet in Tab 1.")
    else:
        upload_day = st.session_state.get("ai_upload_date", today_ist())
        if isinstance(upload_day, str):
            upload_day = datetime.fromisoformat(upload_day[:10]).date()
        st.caption(f"Workbook uploaded: {upload_day.strftime('%d-%b-%Y')} | Slot Available is upload date +2, +3, +4 calendar days (not verified live slots).")
        categories_available = sorted(ai_df["calling_category"].dropna().astype(str).str.strip().loc[lambda x: x.ne("")].unique().tolist())
        st.metric("Unique AI Patients", ai_df["identifier"].nunique())
        fc, fs, fq = st.columns([1.6, 1.2, 1.3])
        with fc:
            selected_categories = st.multiselect("Calling Category", categories_available, key="ai_cat_filter")
        with fs:
            selected_statuses = st.multiselect("Engagement Status",
                sorted(ai_df["engagement_status"].dropna().astype(str).unique().tolist())
                if "engagement_status" in ai_df.columns else [], key="ai_status_filter")
        with fq:
            search_ai = st.text_input("Search Patient ID / Name", key="ai_patient_search")
        filtered = ai_df.copy()
        if selected_categories:
            filtered = filtered[filtered["calling_category"].apply(
                lambda text: str(text).strip() in selected_categories)]
        if selected_statuses and "engagement_status" in filtered.columns:
            filtered = filtered[filtered["engagement_status"].astype(str).isin(selected_statuses)]
        if search_ai.strip():
            q = search_ai.strip().casefold()
            id_match = filtered["identifier"].str.casefold().str.contains(q, regex=False, na=False)
            if "patient_name" in filtered.columns:
                name_match = filtered["patient_name"].fillna("").astype(str).str.casefold().str.contains(q, regex=False)
                filtered = filtered[id_match | name_match]
            else:
                filtered = filtered[id_match]
        st.markdown(f"**Filtered patients:** {len(filtered)}")
        display_columns = [col for col in ["identifier", "patient_name", "language_preference",
            "engagement_status", "calling_category", "ct_in_plan", "ct_completed",
            "ct_should_be_done", "next_ct_scheduled_on", "reporting_date"] if col in filtered.columns]
        st.dataframe(filtered[display_columns], width="stretch", hide_index=True, height=430)
        st.markdown("#### AI Calling Download")
        full_export = ai_export_data(ai_df, upload_day)
        filtered_export = ai_export_data(filtered, upload_day)
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("Download Full AI Calling List (.xlsx)",
                data=ai_excel_bytes(full_export), file_name=f"AI_Calling_Full_{upload_day}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="ai_full_download", type="primary")
        with c2:
            st.download_button("Download Filtered AI Calling List (.xlsx)",
                data=ai_excel_bytes(filtered_export), file_name=f"AI_Calling_Filtered_{upload_day}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="ai_filtered_download")


# ==============================================================================
# TAB 8: CANCEL VERIFICATION (separate from manual calling queue)
# ==============================================================================
with tabs[7]:
    st.subheader("CANCEL Verification")
    st.caption("CANCEL means verification needed, not automatically confirmed. Existing SQL final_action remains unchanged.")
    cancel_all = st.session_state.get("assigned_df")
    if cancel_all is None or cancel_all.empty:
        st.info("Upload today's workbook in Tab 1 first.")
    else:
        cancel_df = cancel_all[cancel_all["clean_action"].fillna("").astype(str).str.upper().eq("CANCEL")].copy()
        st.metric("CANCEL Patients", len(cancel_df))
        if cancel_df.empty:
            st.info("No CANCEL patients in the current workbook.")
        else:
            cc, cs = st.columns([1, 2])
            with cc:
                caller_choices = sorted(cancel_df["assigned_caller"].dropna().astype(str).unique().tolist())
                cancel_caller = st.selectbox("Assigned Caller", ["All"] + caller_choices, key="cancel_caller_filter")
            with cs:
                cancel_search = st.text_input("Search Patient ID / Name", key="cancel_search")
            shown = cancel_df.copy()
            if cancel_caller != "All":
                shown = shown[shown["assigned_caller"].eq(cancel_caller)]
            if cancel_search.strip():
                term = cancel_search.strip().casefold()
                shown = shown[
                    shown["clean_identifier"].astype(str).str.casefold().str.contains(term, regex=False, na=False)
                    | shown["clean_name"].astype(str).str.casefold().str.contains(term, regex=False, na=False)
                ]
            display_cols = ["clean_identifier", "clean_name", "clean_language", "assigned_caller",
                            "clean_reason", "ai_attempts_for_ct_session", "ai_picked_for_ct_session",
                            "manual_attempts_per_ct", "cancellation_criteria_status", "call_outcome", "called_to", "comment"]
            st.dataframe(shown.reindex(columns=display_cols, fill_value=""), width="stretch", hide_index=True)
            if not shown.empty:
                choices = {f"{r.clean_identifier} | {r.clean_name} | {r.assigned_caller}": r.row_uid for r in shown.itertuples()}
                selected = st.selectbox("Select CANCEL Patient for Verification", list(choices), key="cancel_patient_select")
                selected_uid = choices[selected]
                row = shown[shown["row_uid"] == selected_uid].iloc[0]
                st.warning(f"Verification Needed | {row['clean_identifier']} | {row['clean_reason']}")
                st.markdown(f"**Assigned Caller:** {row['assigned_caller']}")
                st.markdown(f"**AI Attempts:** {row.get('ai_attempts_for_ct_session', '')} | **AI Picked:** {row.get('ai_picked_for_ct_session', '')} | **Manual Attempts:** {row.get('manual_attempts_per_ct', '')}")
                special = st.session_state.get("special_requests_df", pd.DataFrame())
                if special is not None and not special.empty:
                    matched = special[special["identifier"].eq(norm_id(row["clean_identifier"]))]
                    if not matched.empty:
                        st.warning("SPECIAL REQUEST / ESCALATION")
                        st.dataframe(matched[["reason", "resolution"]], hide_index=True, width="stretch")
                with st.form(key=f"cancel_verification_{selected_uid}"):
                    existing = str(row.get("call_outcome") or "Pending")
                    outcome = st.selectbox("Call Outcome", CALL_OUTCOMES,
                                           index=CALL_OUTCOMES.index(existing) if existing in CALL_OUTCOMES else 0)
                    cp = st.checkbox("Called Patient")
                    cg = st.checkbox("Called Caregiver")
                    comment = st.text_area("Comment (required)", value=str(row.get("comment") or ""))
                    next_date = st.text_input("Next Call Date / Time", value=str(row.get("next_call_date") or "")) if outcome == "Callback" else ""
                    submitted = st.form_submit_button("Save Verification Outcome", type="primary")
                if submitted:
                    if outcome not in DONE_OUTCOMES:
                        st.error("Select an outcome other than Pending.")
                    elif not comment.strip():
                        st.error("Comment is mandatory.")
                    elif not (cp or cg):
                        st.error("Select Called Patient or Called Caregiver (at least one).")
                    else:
                        save_call_log(
                            row_uid=selected_uid, identifier=str(row["clean_identifier"]),
                            assigned_caller=str(row["assigned_caller"]),
                            reassigned_from=str(row.get("reassigned_from") or ""),
                            call_outcome=outcome, comment=comment.strip(), next_call_date=next_date.strip(),
                            called_to="Patient & Caregiver" if cp and cg else ("Patient" if cp else "Caregiver"),
                            db_path=DB_PATH,
                        )
                        mark_pending_task_done(row.to_dict())
                        _run_assignment(force_fresh=False)
                        st.success("CANCEL verification outcome saved.")
                        st.rerun()
