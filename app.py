from __future__ import annotations

import hashlib
import html as _html
import io
import json
import zipfile
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd
import plotly.express as px
import psycopg
from psycopg.rows import dict_row
from psycopg.types.json import Jsonb
import streamlit as st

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
    {"caller": "Anmol", "primary": "MARATHI", "secondary_1": "HINDI", "tertiary": "ENGLISH", "quaternary": "NONE", "availability": "Full Day Available"},
    {"caller": "Dinesh", "primary": "TELUGU", "secondary_1": "KANNADA", "tertiary": "HINDI", "quaternary": "ENGLISH", "availability": "Full Day Available"},
    {"caller": "Sneha", "primary": "GUJARATI", "secondary_1": "MARATHI", "tertiary": "HINDI", "quaternary": "NONE", "availability": "Full Day Available"},
    {"caller": "Pooja", "primary": "HINDI", "secondary_1": "ENGLISH", "tertiary": "NONE", "quaternary": "NONE", "availability": "Full Day Available"},
    {"caller": "Likhitha", "primary": "TAMIL", "secondary_1": "MALAYALAM", "tertiary": "HINDI", "quaternary": "ENGLISH", "availability": "Full Day Available"},
    {"caller": "Suchalita", "primary": "BENGALI", "secondary_1": "HINDI", "tertiary": "ENGLISH", "quaternary": "NONE", "availability": "Full Day Available"},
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

LANGUAGE_OPTIONS = [
    "NONE", "HINDI", "ENGLISH", "MARATHI", "TAMIL", "TELUGU",
    "KANNADA", "MALAYALAM", "BENGALI", "GUJARATI", "PUNJABI", "ODIA", "ASSAMESE", "URDU",
]
AVAILABILITY_STATUSES: List[str] = [
    "Full Day Available",
    "First Half Leave",
    "Second Half Leave",
    "Full Day Leave",
]

AI_SHEET_NAME = "Daily AI Calling List"
IST = timezone(timedelta(hours=5, minutes=30))
PENDING_KEY = "ct_pending_tasks_v2"
DB_PATH = "call_tracker.db"


def today_ist():
    return datetime.now(IST).date()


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


def is_ai_slot_row(row: Any) -> bool:
    if isinstance(row, dict):
        action = str(row.get("clean_action", "")).upper()
        source = str(row.get("source_tab", ""))
    else:
        action = str(row.get("clean_action", "") if hasattr(row, "get") else getattr(row, "clean_action", "")).upper()
        source = str(row.get("source_tab", "") if hasattr(row, "get") else getattr(row, "source_tab", ""))
    return source == "AI Calling List" or "AI SELECTED" in action


def is_ticket_row(row: Any) -> bool:
    if isinstance(row, dict):
        source = str(row.get("source_tab", ""))
    else:
        source = str(row.get("source_tab", "") if hasattr(row, "get") else getattr(row, "source_tab", ""))
    return source == "Tickets"


def is_read_only_outcome_row(row: Any) -> bool:
    return is_ai_slot_row(row) or is_ticket_row(row)


def pg_connect():
    cfg = st.secrets["postgres"]
    return psycopg.connect(
        host=cfg["host"],
        port=int(cfg.get("port", 5432)),
        dbname=cfg["dbname"],
        user=cfg["user"],
        password=cfg["password"],
        sslmode="require",
        connect_timeout=12,
        row_factory=dict_row,
    )


def init_db(db_path=None):
    with pg_connect() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM public.ct_call_logs LIMIT 0")


def load_excel_data(file_bytes: bytes, sheet_name: Optional[str] = None) -> Tuple[pd.DataFrame, pd.DataFrame, List[str]]:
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
        lambda x: "MANUAL CALL"
        if x in {"KEEP", "MANUAL CALL"}
        else ("AI SELECTED - NOT IN PANEL" if x.startswith("AI SELECTED - NOT IN PANEL") else x)
    )
    df["clean_reason"] = df["final_action_reason"].apply(lambda x: norm_text(x) or "No reason provided")
    df["clean_status"] = df["engagement_status"].apply(lambda x: norm_text(x) or "UNKNOWN")
    df["clean_name"] = df["patient_name"].apply(lambda x: norm_text(x) or "Unknown Patient")
    df["clean_phone"] = df["all_phone_numbers"].apply(norm_text)

    pref_col_candidates = [
        c for c in raw_df.columns
        if str(c).strip().lower() in {"preferred_caller", "preferred caller", "caller_override"}
    ]
    df["clean_preferred_caller"] = raw_df[pref_col_candidates[0]].apply(norm_text) if pref_col_candidates else ""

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
        lambda r: " | ".join([p for p in [norm_text(r["ct_session_name"]), r["clean_scheduled_dt"]] if p]),
        axis=1,
    )

    id_counts = df["clean_identifier"].value_counts()
    dup_ids = set(id_counts[id_counts > 1].index)
    df["is_duplicate_id"] = df["clean_identifier"].isin(dup_ids)
    df["duplicate_count"] = df["clean_identifier"].map(id_counts).fillna(1).astype(int)
    duplicates_df = df[df["is_duplicate_id"]].sort_values(["clean_identifier", "row_order"]).copy()

    df["source_tab"] = "Manual Calling List"
    df["requested_session_date_clean"] = df["clean_scheduled_dt"]
    df["ticket_id_clean"] = ""
    df["requested_by_clean"] = ""
    df["priority_clean"] = ""
    df["ticket_status_clean"] = ""
    df["special_instructions_clean"] = ""
    df["row_uid"] = [f"MAN__{r.clean_identifier or 'NOID'}__R{r.row_order}" for r in df.itertuples()]
    return df, duplicates_df, sheets


def load_tickets_data(file_bytes: bytes, sheet_name: Optional[str] = None) -> pd.DataFrame:
    if file_bytes[:2] != b"PK":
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

    cols_list = list(raw_tdf.columns)
    rows: List[Dict[str, Any]] = []
    for idx, r in enumerate(raw_tdf.itertuples(index=False), start=1):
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

        rows.append({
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
        })
    return pd.DataFrame(rows)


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
    sheet = next((name for name in excel.sheet_names if name.strip().casefold() == AI_SHEET_NAME.casefold()), None)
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
    return df.drop_duplicates(subset=["identifier"], keep="first").reset_index(drop=True)


def ai_export_data(df: pd.DataFrame, upload_date) -> pd.DataFrame:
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
    for idx, tier_col in enumerate(["primary", "secondary_1", "tertiary", "quaternary"], start=1):
        if norm_lang(caller_row.get(tier_col, "NONE")) == target_lang:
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
    manual_overrides = manual_overrides or {}
    existing_assignments = existing_assignments or {}
    locked_row_uids = locked_row_uids or set()

    active_callers = [r._asdict() for r in callers_df.itertuples() if is_caller_active(str(r.availability))]
    active_by_caller = {c["caller"]: c for c in active_callers}
    active_by_name_lower = {str(c["caller"]).strip().lower(): c["caller"] for c in active_callers}
    active_names = [c["caller"] for c in active_callers]

    total_load: Dict[str, int] = {name: 0 for name in active_names}
    primary_load: Dict[str, int] = {name: 0 for name in active_names}

    assigned_caller_list: List[str] = []
    match_reason_list: List[str] = []
    resolved_lang_list: List[str] = []
    unknown_lang_ids: Dict[str, List[str]] = {}

    for row in df.itertuples():
        uid = row.row_uid
        raw_lang = row.clean_language
        resolved_lang = resolve_target_language(raw_lang, aliases)
        resolved_lang_list.append(resolved_lang)

        prev_caller = existing_assignments.get(uid, "")
        if uid in locked_row_uids and prev_caller in active_names:
            assigned_caller_list.append(prev_caller)
            total_load[prev_caller] += 1
            if _caller_language_tier(active_by_caller[prev_caller], resolved_lang) == 1:
                primary_load[prev_caller] += 1
            match_reason_list.append(f"Sticky (Activity Log) -> {prev_caller}")
            continue

        pref_raw = norm_text(
            getattr(row, "clean_preferred_caller", "")
            or manual_overrides.get(uid, "")
            or manual_overrides.get(resolved_lang, "")
        )
        if pref_raw:
            matched_pref = active_by_name_lower.get(pref_raw.lower())
            if matched_pref:
                assigned_caller_list.append(matched_pref)
                total_load[matched_pref] += 1
                if _caller_language_tier(active_by_caller[matched_pref], resolved_lang) == 1:
                    primary_load[matched_pref] += 1
                match_reason_list.append(f"Preferred Caller -> {matched_pref}")
                continue

        if not active_callers:
            assigned_caller_list.append("Unassigned")
            match_reason_list.append("No active caller available")
            continue

        chosen_caller = None
        chosen_tier = None
        for tier in (1, 2, 3, 4):
            tier_pool = [c["caller"] for c in active_callers if _caller_language_tier(c, resolved_lang) == tier]
            if tier_pool:
                chosen_caller = min(
                    tier_pool,
                    key=lambda name: (
                        primary_load[name] if tier == 1 else total_load[name],
                        total_load[name],
                        active_names.index(name),
                    ),
                )
                chosen_tier = tier
                break

        if chosen_caller is not None:
            assigned_caller_list.append(chosen_caller)
            total_load[chosen_caller] += 1
            if chosen_tier == 1:
                primary_load[chosen_caller] += 1
            tier_labels = {1: "Primary", 2: "Secondary 1", 3: "Tertiary", 4: "Quaternary"}
            alias_note = f" (from {raw_lang})" if resolved_lang != raw_lang else ""
            match_reason_list.append(
                f"{tier_labels[chosen_tier]} Balanced [{resolved_lang}{alias_note}] (Load={total_load[chosen_caller]-1})"
            )
        else:
            chosen_caller = min(active_names, key=lambda name: (total_load[name], active_names.index(name)))
            assigned_caller_list.append(chosen_caller)
            total_load[chosen_caller] += 1
            match_reason_list.append(f"Fallback Balanced [{resolved_lang}] (Load={total_load[chosen_caller]-1})")
            unknown_lang_ids.setdefault(resolved_lang, []).append(row.clean_identifier or uid)

    out = df.copy()
    out["resolved_language"] = resolved_lang_list
    out["assigned_caller"] = assigned_caller_list
    out["assignment_basis"] = match_reason_list
    out["reassigned_from"] = out.get("reassigned_from", pd.Series([""] * len(out), index=out.index))
    return out, unknown_lang_ids


def get_reassignment_pool(df: pd.DataFrame, callers_df: pd.DataFrame) -> Tuple[pd.DataFrame, List[str], List[str]]:
    status_map = {str(r.caller): str(r.availability) for r in callers_df.itertuples()}
    inactive_or_half_leave = {
        caller for caller, st_val in status_map.items()
        if st_val in {"Full Day Leave", "Second Half Leave"} or not is_caller_active(st_val)
    }
    eligible_receivers = [
        str(r.caller) for r in callers_df.itertuples()
        if str(r.availability) in {"Full Day Available", "First Half Leave"}
    ]
    if not eligible_receivers:
        eligible_receivers = [str(r.caller) for r in callers_df.itertuples() if is_caller_active(str(r.availability))]
    pool_mask = df["assigned_caller"].isin(inactive_or_half_leave) & (df["call_outcome"].fillna("Pending") == "Pending")
    return df[pool_mask].copy(), sorted(inactive_or_half_leave), eligible_receivers


def apply_uniform_reassignment(df: pd.DataFrame, callers_df: pd.DataFrame) -> Tuple[pd.DataFrame, int]:
    pool_df, _, receivers = get_reassignment_pool(df, callers_df)
    if pool_df.empty or not receivers:
        return df.copy(), 0
    updated = df.copy()
    pending_counts = {
        name: int(((updated["assigned_caller"] == name) & (updated["call_outcome"] == "Pending")).sum())
        for name in receivers
    }
    caller_rows = {str(r.caller): r._asdict() for r in callers_df.itertuples()}
    reassigned_count = 0
    for idx in pool_df.index:
        prev_caller = str(updated.at[idx, "assigned_caller"])
        target_lang = str(updated.at[idx, "resolved_language"])
        chosen = min(
            receivers,
            key=lambda name: (
                pending_counts.get(name, 0),
                _caller_language_tier(caller_rows.get(name, {}), target_lang) or 99,
                receivers.index(name),
            ),
        )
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


def save_call_log(row_uid, identifier, assigned_caller, reassigned_from, call_outcome, comment, next_call_date="", called_to="", db_path=None):
    identifier = norm_id(identifier)
    if not identifier or not norm_text(comment) or call_outcome not in DONE_OUTCOMES or called_to not in ("Patient", "Caregiver", "Patient & Caregiver"):
        return
    with pg_connect() as conn:
        conn.execute(
            """INSERT INTO public.ct_call_logs
            (call_date, patient_identifier, assigned_caller, reassigned_from,
             call_outcome, comment, next_call_date, called_to, updated_at)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,NOW())
            ON CONFLICT (call_date, patient_identifier) DO UPDATE SET
            assigned_caller=EXCLUDED.assigned_caller,
            reassigned_from=EXCLUDED.reassigned_from,
            call_outcome=EXCLUDED.call_outcome, comment=EXCLUDED.comment,
            next_call_date=EXCLUDED.next_call_date, called_to=EXCLUDED.called_to, updated_at=NOW()""",
            (today_ist(), identifier, assigned_caller, reassigned_from, call_outcome, comment, next_call_date, called_to),
        )


def load_call_logs(db_path=None):
    with pg_connect() as conn:
        rows = conn.execute(
            """SELECT patient_identifier, assigned_caller, reassigned_from,
            call_outcome, comment, next_call_date, called_to, updated_at
            FROM public.ct_call_logs WHERE call_date=%s""",
            (today_ist(),),
        ).fetchall()
    return {
        norm_id(r["patient_identifier"]): {
            "identifier": norm_id(r["patient_identifier"]),
            "assigned_caller": r["assigned_caller"] or "",
            "reassigned_from": r["reassigned_from"] or "",
            "call_outcome": r["call_outcome"] or "Pending",
            "comment": r["comment"] or "",
            "next_call_date": r["next_call_date"] or "",
            "called_to": r["called_to"] or "",
            "updated_at": str(r["updated_at"] or ""),
        }
        for r in rows
    }


def load_past_done_identifiers() -> Set[str]:
    with pg_connect() as conn:
        rows = conn.execute(
            """SELECT DISTINCT patient_identifier, call_outcome
            FROM public.ct_call_logs WHERE call_date < %s""",
            (today_ist(),),
        ).fetchall()
    return {
        norm_id(r["patient_identifier"])
        for r in rows
        if (r["call_outcome"] or "") in DONE_OUTCOMES and norm_id(r["patient_identifier"])
    }


def save_setting(key, payload, db_path=None):
    with pg_connect() as conn:
        conn.execute(
            """INSERT INTO public.ct_app_settings(key,value_json,updated_at)
            VALUES (%s,%s,NOW()) ON CONFLICT(key) DO UPDATE
            SET value_json=EXCLUDED.value_json,updated_at=NOW()""",
            (key, Jsonb(payload)),
        )


def load_setting(key, default, db_path=None):
    with pg_connect() as conn:
        row = conn.execute("SELECT value_json FROM public.ct_app_settings WHERE key=%s", (key,)).fetchone()
    return row["value_json"] if row and row["value_json"] is not None else default


def save_shared_workbook(df, duplicates_df, sheets, file_name, sheet_name, tickets_df=None, file_bytes=None, db_path=None):
    if file_bytes is None:
        raise ValueError("Workbook bytes required for persistent storage")
    with pg_connect() as conn:
        conn.execute(
            """INSERT INTO public.ct_shared_workbook
            (id,file_name,sheet_name,uploaded_at,file_bytes) VALUES (1,%s,%s,NOW(),%s)
            ON CONFLICT(id) DO UPDATE SET file_name=EXCLUDED.file_name,
            sheet_name=EXCLUDED.sheet_name,uploaded_at=NOW(),file_bytes=EXCLUDED.file_bytes""",
            (file_name, sheet_name, file_bytes),
        )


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
            done = bool(old.get("done")) if (old and old.get("version") == version) else False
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
    tasks = load_setting(PENDING_KEY, {})
    current = [manual_df]
    if tickets_df is not None and not tickets_df.empty:
        current.append(tickets_df)
    combined = pd.concat(current, ignore_index=True, sort=False)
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
    with pg_connect() as conn:
        return conn.execute("SELECT file_name, uploaded_at FROM public.ct_shared_workbook WHERE id=1").fetchone()


def load_shared_workbook(db_path=None):
    with pg_connect() as conn:
        row = conn.execute(
            "SELECT file_name,sheet_name,uploaded_at,file_bytes FROM public.ct_shared_workbook WHERE id=1"
        ).fetchone()
    if not row or not row["file_bytes"]:
        return None
    uploaded = row["uploaded_at"]
    if uploaded and uploaded.astimezone(IST).date() != today_ist():
        return None
    raw = bytes(row["file_bytes"])
    df, duplicates, sheets = load_excel_data(raw, sheet_name=row["sheet_name"])
    return {
        "special_df": load_special_requests(raw),
        "ai_df": load_ai_calling_data(raw),
        "ai_upload_date": uploaded.astimezone(IST).date(),
        "file_name": row["file_name"],
        "sheet_name": row["sheet_name"],
        "uploaded_at": str(uploaded),
        "df": df,
        "duplicates_df": duplicates,
        "tickets_df": load_tickets_data(raw),
        "sheets": sheets,
    }


def build_appended_master_df(assigned_df, existing_master_df=None):
    with pg_connect() as conn:
        rows = conn.execute(
            """SELECT call_date AS "Date", patient_identifier AS "Identifier",
            assigned_caller AS "Assigned_Caller", call_outcome AS "Call_Outcome",
            comment AS "Comment", called_to AS "Called_To", next_call_date AS "Next_Call_Date",
            reassigned_from AS "Reassigned_From", updated_at AS "Updated_At"
            FROM public.ct_call_logs ORDER BY call_date DESC, patient_identifier"""
        ).fetchall()
    return pd.DataFrame(
        rows,
        columns=["Date", "Identifier", "Assigned_Caller", "Call_Outcome", "Comment", "Called_To", "Next_Call_Date", "Reassigned_From", "Updated_At"],
    ).fillna("")


def get_past_history_for_identifier(identifier, master_df=None):
    with pg_connect() as conn:
        rows = conn.execute(
            """SELECT call_date AS "Date", assigned_caller AS "Assigned_Caller",
            call_outcome AS "Call_Outcome", comment AS "Comment", called_to AS "Called_To",
            next_call_date AS "Next_Call_Date"
            FROM public.ct_call_logs WHERE patient_identifier=%s AND call_date < %s
            ORDER BY call_date DESC""",
            (norm_id(identifier), today_ist()),
        ).fetchall()
    df = pd.DataFrame(rows)
    if df.empty:
        return pd.DataFrame(columns=["Date", "Assigned_Caller", "Call_Outcome", "Comment", "Called_To", "Next_Call_Date"])
    return df.fillna("")


def build_master_excel_bytes(master_df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    export_df = master_df.copy()
    for col in export_df.columns:
        if isinstance(export_df[col].dtype, pd.DatetimeTZDtype):
            export_df[col] = export_df[col].dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
        elif export_df[col].dtype == "object":
            export_df[col] = export_df[col].map(
                lambda v: v.astimezone(IST).replace(tzinfo=None) if isinstance(v, datetime) and v.tzinfo is not None else v
            )
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Master_Data", index=False)
    output.seek(0)
    return output.getvalue()


st.set_page_config(
    page_title="Daily CT Call Assignment & Tracker",
    page_icon="🩺",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .stApp { background-color: #F6F9FB; color: #1E293B; }
    .hero-banner {
        background: linear-gradient(120deg, #0F4C5C 0%, #16697A 60%, #1B9AAA 100%);
        color: #FFFFFF; padding: 1.25rem 1.6rem; border-radius: 14px;
        box-shadow: 0 6px 20px rgba(15, 76, 92, 0.14); margin-bottom: 1.1rem;
    }
    .hero-title { font-size: 1.55rem; font-weight: 700; margin: 0; letter-spacing: -0.01em; }
    .hero-sub { font-size: 0.9rem; opacity: 0.92; margin-top: 0.25rem; }
    .kpi-card {
        background: #FFFFFF; border: 1px solid #E2E8F0; border-top: 4px solid #0F4C5C;
        border-radius: 12px; padding: 0.85rem 1rem; box-shadow: 0 2px 8px rgba(15, 76, 92, 0.05);
    }
    .kpi-card.teal { border-top-color: #1B9AAA; }
    .kpi-card.amber { border-top-color: #D97706; }
    .kpi-card.rose { border-top-color: #DC2626; }
    .kpi-card.emerald { border-top-color: #059669; }
    .kpi-label { font-size: 0.76rem; font-weight: 600; text-transform: uppercase; letter-spacing: 0.04em; color: #64748B; }
    .kpi-value { font-size: 1.5rem; font-weight: 700; color: #0F172A; margin-top: 0.15rem; }
    .action-badge { display: inline-block; padding: 0.2rem 0.6rem; border-radius: 999px; font-size: 0.76rem; font-weight: 600; margin-right: 0.35rem; }
    .badge-manual { background: #E0F2FE; color: #0369A1; }
    .badge-ai { background: #EEF2FF; color: #4338CA; }
    .badge-postpone { background: #FEF3C7; color: #B45309; }
    .badge-keep { background: #DCFCE7; color: #15803D; }
    .badge-cancel { background: #FEE2E2; color: #B91C1C; }
    .detail-box { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 12px; padding: 1rem 1.2rem; box-shadow: 0 2px 10px rgba(15, 76, 92, 0.06); }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
init_db(DB_PATH)


def render_action_badge(action_text: str) -> str:
    act = (action_text or "").upper()
    cls = (
        "badge-ai" if "AI SELECTED" in act
        else "badge-postpone" if "POSTPONE" in act
        else "badge-keep" if "KEEP" in act
        else "badge-cancel" if "CANCEL" in act
        else "badge-manual"
    )
    return f"<span class='action-badge {cls}'>{_html.escape(action_text)}</span>"


def _merge_saved_logs(df: pd.DataFrame) -> pd.DataFrame:
    logs = load_call_logs(DB_PATH)
    out = df.copy()
    outcomes, comments, called_to_values, next_dates, saved_callers, saved_reassigned = [], [], [], [], [], []
    for r in out.itertuples():
        rec = logs.get(norm_id(r.clean_identifier))
        outcomes.append((rec or {}).get("call_outcome") or "Pending")
        comments.append((rec or {}).get("comment") or "")
        called_to_values.append((rec or {}).get("called_to") or "")
        next_dates.append((rec or {}).get("next_call_date") or "")
        saved_callers.append((rec or {}).get("assigned_caller") or "")
        saved_reassigned.append((rec or {}).get("reassigned_from") or "")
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
    existing_map: Dict[str, str] = {}
    locked_uids: set = set()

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

    combined_input = _merge_saved_logs(merge_pending_tasks(merged, tickets_base_df))
    assigned_df, unknown_lang_map = assign_calls_balanced(
        df=combined_input,
        callers_df=callers_df,
        aliases=aliases,
        manual_overrides=overrides,
        existing_assignments=existing_map,
        locked_row_uids=locked_uids,
    )
    assigned_df["action_filter_group"] = assigned_df["clean_action"].fillna("UNSPECIFIED").astype(str).apply(
        lambda x: "MANUAL CALL"
        if x in {"KEEP", "MANUAL CALL"}
        else ("AI SELECTED - NOT IN PANEL" if x.startswith("AI SELECTED - NOT IN PANEL") else x)
    )
    for idx in assigned_df.index:
        uid = str(assigned_df.at[idx, "row_uid"])
        is_done_today = str(assigned_df.at[idx, "call_outcome"] or "") in DONE_OUTCOMES
        saved = saved_reassignments.get(uid)
        if saved and not is_done_today:
            assigned_df.at[idx, "assigned_caller"] = saved["to"]
            assigned_df.at[idx, "reassigned_from"] = saved["from"]
            assigned_df.at[idx, "assignment_basis"] = "Saved Half-Day Reassignment"
        prev_r = str(assigned_df.at[idx, "saved_reassigned_from"] or "").strip()
        if prev_r and not str(assigned_df.at[idx, "reassigned_from"] or "").strip():
            assigned_df.at[idx, "reassigned_from"] = prev_r

    assigned_df["assignment_status"] = assigned_df["reassigned_from"].fillna("").astype(str).apply(
        lambda x: "REASSIGNED" if x.strip() else "ORIGINAL"
    )
    st.session_state["assigned_df"] = assigned_df
    st.session_state["unknown_lang_map"] = unknown_lang_map
    st.session_state["past_done_ids"] = load_past_done_identifiers()


def _init_state() -> None:
    if st.session_state.get("active_day") != str(today_ist()):
        for key in ("raw_loaded_df", "tickets_loaded_df", "assigned_df", "file_sig", "shared_file_name", "shared_uploaded_at", "ai_calling_df", "ai_upload_date", "past_done_ids"):
            st.session_state.pop(key, None)
        st.session_state["active_day"] = str(today_ist())
    st.session_state.setdefault("callers_df", pd.DataFrame(load_setting("callers_master", DEFAULT_CALLERS, DB_PATH)))
    st.session_state.setdefault("lang_aliases", load_setting("lang_aliases", DEFAULT_LANGUAGE_ALIASES, DB_PATH))
    st.session_state.setdefault("manual_overrides", load_setting("manual_overrides", {}, DB_PATH))
    st.session_state.setdefault("assigned_df", None)
    st.session_state.setdefault("duplicates_df", pd.DataFrame())
    st.session_state.setdefault("available_sheets", [])
    st.session_state.setdefault("file_sig", None)
    st.session_state.setdefault("past_done_ids", set())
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
    st.session_state.setdefault("ai_calling_df", pd.DataFrame())
    st.session_state.setdefault("ai_upload_date", today_ist())


_init_state()

st.markdown(
    """
    <div class="hero-banner">
        <div class="hero-title">Daily CT Call Assignment & Live Tracker</div>
        <div class="hero-sub">Healthcare Calling Ops • Primary-First Load Balancing • Past-Outcome Queue Suppression • Live Outcome Logging</div>
    </div>
    """,
    unsafe_allow_html=True,
)

latest_upload = load_latest_upload_metadata()
with st.sidebar:
    st.markdown("### Ops Control")
    if latest_upload:
        uploaded_time = latest_upload["uploaded_at"]
        upload_label = uploaded_time.astimezone(IST).strftime("%d-%b-%Y %I:%M %p IST") if uploaded_time else "Unknown"
        st.success(f"**Last Uploaded File (Shared):** {latest_upload['file_name']}\n\n**Uploaded At:** {upload_label}")
    else:
        st.info("No shared workbook uploaded yet.")
    assigned_now = st.session_state.get("assigned_df")
    if assigned_now is not None and not assigned_now.empty:
        st.info(f"**Current Date:** {datetime.now(IST).strftime('%d-%b-%Y')}")
        st.caption(f"Total Rows Loaded: **{len(assigned_now)}** | Unique IDs: **{assigned_now['clean_identifier'].nunique()}**")

tabs = st.tabs([
    "1. Upload & Caller Setup",
    "2. Today's Assignment",
    "3. Caller Queues",
    "4. Half-Day Leave & Reassignment",
    "5. Load & Duplicates",
    "6. Export Report",
    "7. Today's AI Calling List",
    "8. CANCEL Verification",
])

with tabs[0]:
    col_up, col_cfg = st.columns([1.15, 1.35], gap="large")
    with col_up:
        st.subheader("1. Upload Daily Calling Workbook")
        uploaded_file = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"], key="ct_excel_uploader")
        if uploaded_file is not None:
            file_bytes = uploaded_file.getvalue()
            sig = (uploaded_file.name, hashlib.sha256(file_bytes).hexdigest())
            if st.session_state["file_sig"] != sig:
                df_loaded, dups_loaded, sheets_list = load_excel_data(file_bytes, sheet_name="Manual Calling List")
                t_loaded = load_tickets_data(file_bytes)
                st.session_state["special_requests_df"] = load_special_requests(file_bytes)
                st.session_state["ai_calling_df"] = load_ai_calling_data(file_bytes)
                st.session_state["ai_upload_date"] = today_ist()
                st.session_state["raw_loaded_df"] = df_loaded
                st.session_state["tickets_loaded_df"] = t_loaded
                st.session_state["duplicates_df"] = dups_loaded
                st.session_state["available_sheets"] = sheets_list
                st.session_state["file_sig"] = sig
                st.session_state["shared_file_name"] = uploaded_file.name
                st.session_state["shared_uploaded_at"] = datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S")
                save_shared_workbook(df_loaded, dups_loaded, sheets_list, uploaded_file.name, "Manual Calling List", t_loaded, file_bytes, DB_PATH)
                register_pending_upload(df_loaded, t_loaded)
                _run_assignment(force_fresh=False)
                st.success(f"Loaded & shared `{uploaded_file.name}`.")

        st.markdown("---")
        st.subheader("Separate Ticket File Upload")
        ticket_upload = st.file_uploader("Upload Tickets (.xlsx / .csv)", type=["xlsx", "csv"], key="separate_ticket_uploader")
        if ticket_upload is not None and st.button("Import Ticket File", type="primary", key="import_separate_tickets"):
            ticket_frame = load_tickets_data(ticket_upload.getvalue())
            if ticket_frame.empty:
                st.error("No ticket rows found.")
            else:
                register_pending_upload(pd.DataFrame(), ticket_frame)
                if st.session_state.get("raw_loaded_df") is not None:
                    _run_assignment(force_fresh=False)
                st.success(f"Imported {len(ticket_frame)} ticket rows.")
                st.rerun()

    with col_cfg:
        st.subheader("2. Caller Master & Availability")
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
                "availability": st.column_config.SelectboxColumn("Availability", options=AVAILABILITY_STATUSES, required=True),
            },
            key="callers_master_editor",
        )
        if st.button("Save Callers & Run Balanced Assignment", type="primary"):
            cleaned_c = edited_callers.copy()
            cleaned_c["caller"] = cleaned_c["caller"].apply(norm_text)
            cleaned_c = cleaned_c[cleaned_c["caller"] != ""].reset_index(drop=True)
            for col in ["primary", "secondary_1", "tertiary", "quaternary"]:
                cleaned_c[col] = cleaned_c[col].apply(lambda x: norm_text(x).upper() or "NONE")
            st.session_state["callers_df"] = cleaned_c
            save_setting("callers_master", cleaned_c.to_dict(orient="records"), DB_PATH)
            _run_assignment(force_fresh=False)
            st.success("Callers saved and balanced assignment updated.")
            st.rerun()

with tabs[1]:
    adf = st.session_state.get("assigned_df")
    if adf is None or adf.empty:
        st.info("Upload a workbook in Tab 1 first.")
    else:
        manual_mask = adf["source_tab"].eq("Manual Calling List")
        manual_cnt = int((manual_mask & adf["clean_action"].str.contains("MANUAL CALL|KEEP", regex=True, na=False) & ~adf["clean_action"].str.contains("AI SELECTED", na=False)).sum())
        ai_cnt = int((manual_mask & adf["clean_action"].str.contains("AI SELECTED", na=False)).sum())
        cancel_cnt = int((manual_mask & adf["clean_action"].str.upper().str.contains("CANCEL", na=False)).sum())
        tickets_cnt = int((adf["source_tab"] == "Tickets").sum())
        done_cnt = int(adf["call_outcome"].isin(DONE_OUTCOMES).sum())
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Total Rows", len(adf))
        c2.metric("Manual Call", manual_cnt)
        c3.metric("AI Selected", ai_cnt)
        c4.metric("CANCEL", cancel_cnt)
        c5.metric("Tickets / Done", f"{tickets_cnt} / {done_cnt}")
        overview_cols = [
            "source_tab", "assigned_caller", "clean_identifier", "clean_name",
            "clean_language", "clean_action", "clean_reason", "assignment_status",
            "reassigned_from", "session_slot", "clean_phone", "call_outcome", "called_to", "comment",
        ]
        st.dataframe(adf.reindex(columns=overview_cols, fill_value=""), width="stretch", hide_index=True, height=460)

with tabs[2]:
    adf = st.session_state.get("assigned_df")
    if adf is None or adf.empty:
        st.info("Upload a workbook in Tab 1 first.")
    else:
        past_done_ids: Set[str] = st.session_state.get("past_done_ids", set())
        active_queue_df = adf[~adf["clean_identifier"].apply(norm_id).isin(past_done_ids)].copy()
        suppressed_cnt = len(adf) - len(active_queue_df)
        if suppressed_cnt > 0:
            st.caption(f"Hidden from Caller Queues (past DB outcome already filled): **{suppressed_cnt}** rows (Manual & Tickets).")

        caller_tabs_list = ["All"] + [str(r.caller) for r in st.session_state["callers_df"].itertuples()]
        selected_caller = st.radio("Select Caller Queue", options=caller_tabs_list, horizontal=True, key="caller_queue_selector")
        q_df = active_queue_df.copy() if selected_caller == "All" else active_queue_df[active_queue_df["assigned_caller"] == selected_caller].copy()

        if not q_df.empty:
            priority_info = q_df.apply(queue_priority, axis=1)
            q_df["priority"] = priority_info.map(lambda x: x[0])
            q_df["priority_group"] = priority_info.map(lambda x: x[1])
            q_df = q_df.sort_values(["priority", "row_order"], kind="stable")

        compact_cols = [
            "priority_group", "row_uid", "source_tab", "assigned_caller", "clean_identifier",
            "clean_name", "clean_language", "clean_action", "clean_reason", "session_slot",
            "clean_phone", "call_outcome", "called_to", "comment",
        ]
        st.dataframe(q_df.reindex(columns=compact_cols, fill_value="").drop(columns=["row_uid"]), width="stretch", hide_index=True, height=300)

        if not q_df.empty:
            row_options = {f"{r.clean_identifier} — {r.clean_name} [{r.clean_action}] ({r.row_uid})": r.row_uid for r in q_df.itertuples()}
            picked_uid = row_options[st.selectbox("Select Identifier", options=list(row_options.keys()), key=f"pick_row_{selected_caller}")]
            rec_row = q_df[q_df["row_uid"] == picked_uid].iloc[0]

            left_ctx, right_form = st.columns([1.35, 1.0], gap="large")
            with left_ctx:
                st.markdown(f"**Identifier:** `{rec_row['clean_identifier']}` | **Patient:** {rec_row['clean_name']} | **Language:** `{rec_row['clean_language']}`")
                st.markdown(f"{render_action_badge(str(rec_row['clean_action']))} **Reason:** {rec_row['clean_reason']}", unsafe_allow_html=True)
                past_hist_df = get_past_history_for_identifier(str(rec_row["clean_identifier"]))
                if not past_hist_df.empty:
                    st.dataframe(past_hist_df, width="stretch", hide_index=True, height=150)

            with right_form:
                if is_read_only_outcome_row(rec_row):
                    label = "AI slot" if is_ai_slot_row(rec_row) else "Ticket"
                    st.info(f"Outcome logging is disabled for {label} rows here. View context & history on the left.")
                else:
                    cur_outcome = str(rec_row.get("call_outcome") or "Pending")
                    new_outcome = st.selectbox("Call Outcome", options=CALL_OUTCOMES, index=CALL_OUTCOMES.index(cur_outcome) if cur_outcome in CALL_OUTCOMES else 0, key=f"outcome_{picked_uid}")
                    called_patient = st.checkbox("Called Patient", key=f"called_patient_{picked_uid}")
                    called_caregiver = st.checkbox("Called Caregiver", key=f"called_caregiver_{picked_uid}")
                    new_comment = st.text_area("Comment", value=str(rec_row.get("comment") or ""), key=f"comment_{picked_uid}")
                    next_dt_str = st.text_input("Next Call Date / Time", value=str(rec_row.get("next_call_date") or ""), key=f"nextdt_{picked_uid}") if new_outcome == "Callback" else ""
                    if st.button("Save Call Entry", type="primary", key=f"save_entry_{picked_uid}"):
                        if new_outcome == "Pending" or not new_comment.strip() or not (called_patient or called_caregiver):
                            st.error("Select an outcome, enter a comment, and check Patient/Caregiver.")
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
                            st.success("Saved.")
                            st.rerun()

with tabs[3]:
    adf = st.session_state.get("assigned_df")
    if adf is not None and not adf.empty:
        pool_df, affected_callers, receivers = get_reassignment_pool(adf, st.session_state["callers_df"])
        st.write(f"Affected: {affected_callers} | Receivers: {receivers} | Pending: {len(pool_df)}")
        if not pool_df.empty and st.button("Yes, Uniformly Assign", type="primary"):
            reassigned_df, moved_cnt = apply_uniform_reassignment(adf, st.session_state["callers_df"])
            st.session_state["assigned_df"] = reassigned_df
            st.success(f"Reassigned {moved_cnt} rows.")
            st.rerun()

with tabs[4]:
    adf = st.session_state.get("assigned_df")
    if adf is not None and not adf.empty:
        summary = adf.groupby("assigned_caller").agg(total=("row_uid", "count"), done=("call_outcome", lambda s: int(s.isin(DONE_OUTCOMES).sum()))).reset_index()
        summary["pending"] = summary["total"] - summary["done"]
        st.dataframe(summary, width="stretch", hide_index=True)
        fig = px.bar(summary.melt(id_vars="assigned_caller", value_vars=["done", "pending"], var_name="Status", value_name="Rows"), x="assigned_caller", y="Rows", color="Status", barmode="stack")
        st.plotly_chart(fig, width="stretch")

with tabs[5]:
    master_df = build_appended_master_df(st.session_state.get("assigned_df"))
    st.dataframe(master_df, width="stretch", hide_index=True, height=400)
    st.download_button("Download Master Data (.xlsx)", build_master_excel_bytes(master_df), file_name="CT_Master_Data.xlsx", type="primary")

with tabs[6]:
    ai_df = st.session_state.get("ai_calling_df", pd.DataFrame())
    if ai_df is None or ai_df.empty:
        st.info("No AI calling list loaded.")
    else:
        upload_day = st.session_state.get("ai_upload_date", today_ist())
        if isinstance(upload_day, str):
            upload_day = datetime.fromisoformat(upload_day[:10]).date()
        st.dataframe(ai_df, width="stretch", hide_index=True, height=400)
        st.download_button("Download Full AI Calling List (.xlsx)", ai_excel_bytes(ai_export_data(ai_df, upload_day)), file_name=f"AI_Calling_Full_{upload_day}.xlsx", type="primary")

with tabs[7]:
    cancel_all = st.session_state.get("assigned_df")
    if cancel_all is not None and not cancel_all.empty:
        cancel_df = cancel_all[cancel_all["clean_action"].fillna("").astype(str).str.upper().str.contains("CANCEL", na=False)]
        st.metric("CANCEL Patients", len(cancel_df))
        st.dataframe(cancel_df[["clean_identifier", "clean_name", "clean_language", "assigned_caller", "clean_reason", "call_outcome", "comment"]], width="stretch", hide_index=True)
