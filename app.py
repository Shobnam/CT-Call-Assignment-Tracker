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
    {
        "caller": "Anmol",
        "primary": "MARATHI",
        "secondary_1": "NONE",
        "tertiary": "NONE",
        "quaternary": "NONE",
        "availability": "Full Day Available",
    },
    {
        "caller": "Dinesh",
        "primary": "TELUGU",
        "secondary_1": "KANNADA",
        "tertiary": "NONE",
        "quaternary": "NONE",
        "availability": "Full Day Available",
    },
    {
        "caller": "Sneha",
        "primary": "GUJARATI",
        "secondary_1": "HINDI",
        "tertiary": "NONE",
        "quaternary": "NONE",
        "availability": "Full Day Available",
    },
    {
        "caller": "Pooja",
        "primary": "HINDI",
        "secondary_1": "NONE",
        "tertiary": "NONE",
        "quaternary": "NONE",
        "availability": "Full Day Available",
    },
    {
        "caller": "Likhitha",
        "primary": "HINDI",
        "secondary_1": "TAMIL",
        "tertiary": "MALAYALAM",
        "quaternary": "ENGLISH",
        "availability": "Full Day Available",
    },
    {
        "caller": "Suchalita",
        "primary": "HINDI",
        "secondary_1": "BENGALI",
        "tertiary": "ENGLISH",
        "quaternary": "NONE",
        "availability": "Full Day Available",
    },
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
        "Manual Calling List" if "Manual Calling List" in sheets else sheets[0]
    )
    raw_df = pd.read_excel(excel_file, sheet_name=target_sheet)

    for col in EXPECTED_25_COLUMNS:
        if col not in raw_df.columns:
            raw_df[col] = None

    df = raw_df.copy()
    df["row_order"] = range(1, len(df) + 1)
    df["clean_identifier"] = df["identifier"].apply(norm_id)
    df["clean_language"] = df["language_preference"].apply(norm_lang)
    df["clean_action"] = df["final_action"].apply(lambda x: norm_text(x).upper() or "UNSPECIFIED")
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
    df["row_uid"] = [
        f"{r.clean_identifier or 'NOID'}__R{r.row_order}" for r in df.itertuples()
    ]
    return df, duplicates_df, sheets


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
def init_db(db_path: str = "call_tracker.db") -> None:
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS call_logs (
                row_uid TEXT PRIMARY KEY,
                identifier TEXT,
                assigned_caller TEXT,
                reassigned_from TEXT,
                call_outcome TEXT,
                comment TEXT,
                next_call_date TEXT,
                updated_at TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY,
                value_json TEXT
            )
            """
        )
        conn.commit()


def save_call_log(
    row_uid: str,
    identifier: str,
    assigned_caller: str,
    reassigned_from: str,
    call_outcome: str,
    comment: str,
    next_call_date: str = "",
    db_path: str = "call_tracker.db",
) -> None:
    init_db(db_path)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO call_logs (
                row_uid, identifier, assigned_caller, reassigned_from,
                call_outcome, comment, next_call_date, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(row_uid) DO UPDATE SET
                identifier = excluded.identifier,
                assigned_caller = excluded.assigned_caller,
                reassigned_from = excluded.reassigned_from,
                call_outcome = excluded.call_outcome,
                comment = excluded.comment,
                next_call_date = excluded.next_call_date,
                updated_at = excluded.updated_at
            """,
            (
                row_uid,
                identifier,
                assigned_caller,
                reassigned_from,
                call_outcome,
                comment,
                next_call_date,
                now_str,
            ),
        )
        conn.commit()


def load_call_logs(db_path: str = "call_tracker.db") -> Dict[str, Dict[str, str]]:
    init_db(db_path)
    with sqlite3.connect(db_path) as conn:
        cur = conn.execute(
            """
            SELECT row_uid, identifier, assigned_caller, reassigned_from,
                   call_outcome, comment, next_call_date, updated_at
            FROM call_logs
            """
        )
        rows = cur.fetchall()
    result: Dict[str, Dict[str, str]] = {}
    for r in rows:
        result[r[0]] = {
            "identifier": r[1] or "",
            "assigned_caller": r[2] or "",
            "reassigned_from": r[3] or "",
            "call_outcome": r[4] or "Pending",
            "comment": r[5] or "",
            "next_call_date": r[6] or "",
            "updated_at": r[7] or "",
        }
    return result


def save_setting(key: str, payload: Any, db_path: str = "call_tracker.db") -> None:
    init_db(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO app_settings (key, value_json) VALUES (?, ?)
            ON CONFLICT(key) DO UPDATE SET value_json = excluded.value_json
            """,
            (key, json.dumps(payload)),
        )
        conn.commit()


def load_setting(key: str, default: Any, db_path: str = "call_tracker.db") -> Any:
    init_db(db_path)
    with sqlite3.connect(db_path) as conn:
        cur = conn.execute("SELECT value_json FROM app_settings WHERE key = ?", (key,))
        row = cur.fetchone()
    if not row:
        return default
    try:
        return json.loads(row[0])
    except Exception:
        return default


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


def _merge_saved_logs(df: pd.DataFrame) -> pd.DataFrame:
    logs = load_call_logs(DB_PATH)
    out = df.copy()
    outcomes = []
    comments = []
    next_dates = []
    saved_callers = []
    saved_reassigned = []

    for r in out.itertuples():
        uid = r.row_uid
        rec = logs.get(uid)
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


def _run_assignment(force_fresh: bool = False) -> None:
    base_df = st.session_state.get("raw_loaded_df")
    if base_df is None or base_df.empty:
        return

    callers_df = st.session_state["callers_df"]
    aliases = st.session_state["lang_aliases"]
    overrides = st.session_state["manual_overrides"]

    merged = _merge_saved_logs(base_df)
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

    assigned_df, unknown_lang_map = assign_calls_balanced(
        df=merged,
        callers_df=callers_df,
        aliases=aliases,
        manual_overrides=overrides,
        existing_assignments=existing_map,
        locked_row_uids=locked_uids,
    )

    # Restore reassigned_from if already present in DB
    for idx in assigned_df.index:
        prev_r = str(assigned_df.at[idx, "saved_reassigned_from"] or "").strip()
        if prev_r:
            assigned_df.at[idx, "reassigned_from"] = prev_r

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
    assigned_now = st.session_state.get("assigned_df")
    if assigned_now is not None and not assigned_now.empty:
        rep_dates = [d for d in assigned_now["clean_reporting_dt"].dropna().unique() if str(d).strip()]
        st.info(f"**Reporting Date:** {', '.join(rep_dates) if rep_dates else 'N/A'}")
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

tabs = st.tabs(
    [
        "1. Upload & Caller Setup",
        "2. Today's Assignment",
        "3. Caller Queues",
        "4. Half-Day Leave & Reassignment",
        "5. Load & Duplicates",
        "6. Export Report",
    ]
)

# ==============================================================================
# TAB 1: UPLOAD & CALLER SETUP
# ==============================================================================
with tabs[0]:
    col_up, col_cfg = st.columns([1.15, 1.35], gap="large")

    with col_up:
        st.subheader("1. Upload Daily Calling Workbook")
        uploaded_file = st.file_uploader(
            "Upload Excel (.xlsx) containing `Manual Calling List`",
            type=["xlsx"],
            key="ct_excel_uploader",
        )
        if uploaded_file is not None:
            file_bytes = uploaded_file.getvalue()
            sig = (uploaded_file.name, len(file_bytes))
            if st.session_state["file_sig"] != sig:
                df_loaded, dups_loaded, sheets_list = load_excel_data(file_bytes)
                st.session_state["raw_loaded_df"] = df_loaded
                st.session_state["duplicates_df"] = dups_loaded
                st.session_state["available_sheets"] = sheets_list
                st.session_state["file_sig"] = sig
                _run_assignment(force_fresh=False)
                st.success(f"Loaded `{uploaded_file.name}` ({len(df_loaded)} rows).")

            if st.session_state["available_sheets"]:
                chosen_sheet = st.selectbox(
                    "Active Sheet",
                    options=st.session_state["available_sheets"],
                    index=(
                        st.session_state["available_sheets"].index("Manual Calling List")
                        if "Manual Calling List" in st.session_state["available_sheets"]
                        else 0
                    ),
                )
                if st.button("Reload Selected Sheet & Re-Balance"):
                    df_loaded, dups_loaded, _ = load_excel_data(file_bytes, sheet_name=chosen_sheet)
                    st.session_state["raw_loaded_df"] = df_loaded
                    st.session_state["duplicates_df"] = dups_loaded
                    _run_assignment(force_fresh=True)
                    st.rerun()

        st.markdown("---")
        st.subheader("2. Language Fallback / Alias & Ask Option")
        st.caption("Default rule maps `PUNJABI` & `OTHERS:PUNJABI` → `HINDI`. Add custom mappings below:")

        aliases_df = pd.DataFrame(
            [{"Patient Language": k, "Maps To": v} for k, v in st.session_state["lang_aliases"].items()]
        )
        edited_aliases = st.data_editor(
            aliases_df,
            num_rows="dynamic",
            use_container_width=True,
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
            use_container_width=True,
            column_config={
                "caller": st.column_config.TextColumn("Caller", required=True),
                "primary": st.column_config.TextColumn("Primary", required=True),
                "secondary_1": st.column_config.TextColumn("Secondary 1"),
                "tertiary": st.column_config.TextColumn("Tertiary"),
                "quaternary": st.column_config.TextColumn("Quaternary"),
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
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        total_rows = len(adf)
        unique_ids = int(adf["clean_identifier"].nunique())
        manual_cnt = int((adf["clean_action"] == "MANUAL CALL").sum())
        ai_cnt = int(adf["clean_action"].str.contains("AI SELECTED", na=False).sum())
        other_actions_cnt = int(
            (~adf["clean_action"].isin(["MANUAL CALL"]) & ~adf["clean_action"].str.contains("AI SELECTED", na=False)).sum()
        )
        done_cnt = int(adf["call_outcome"].isin(DONE_OUTCOMES).sum())

        k1, k2, k3, k4, k5, k6 = st.columns(6)
        k1.markdown(f"<div class=\x27kpi-card\x27><div class=\x27kpi-label\x27>Total Rows</div><div class=\x27kpi-value\x27>{total_rows}</div></div>", unsafe_allow_html=True)
        k2.markdown(f"<div class=\x27kpi-card teal\x27><div class=\x27kpi-label\x27>Unique IDs</div><div class=\x27kpi-value\x27>{unique_ids}</div></div>", unsafe_allow_html=True)
        k3.markdown(f"<div class=\x27kpi-card\x27><div class=\x27kpi-label\x27>Manual Call</div><div class=\x27kpi-value\x27>{manual_cnt}</div></div>", unsafe_allow_html=True)
        k4.markdown(f"<div class=\x27kpi-card teal\x27><div class=\x27kpi-label\x27>AI Selected</div><div class=\x27kpi-value\x27>{ai_cnt}</div></div>", unsafe_allow_html=True)
        k5.markdown(f"<div class=\x27kpi-card amber\x27><div class=\x27kpi-label\x27>Keep / Postpone / Cancel</div><div class=\x27kpi-value\x27>{other_actions_cnt}</div></div>", unsafe_allow_html=True)
        k6.markdown(f"<div class=\x27kpi-card emerald\x27><div class=\x27kpi-label\x27>Logged / Done</div><div class=\x27kpi-value\x27>{done_cnt}</div></div>", unsafe_allow_html=True)

        st.markdown(" ")
        f1, f2, f3, f4 = st.columns(4)
        with f1:
            caller_filter = st.multiselect(
                "Filter by Caller",
                options=sorted(adf["assigned_caller"].unique()),
                default=[],
            )
        with f2:
            action_filter = st.multiselect(
                "Filter by Final Action",
                options=sorted(adf["clean_action"].unique()),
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
        if caller_filter:
            view_df = view_df[view_df["assigned_caller"].isin(caller_filter)]
        if action_filter:
            view_df = view_df[view_df["clean_action"].isin(action_filter)]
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
            "assigned_caller",
            "clean_identifier",
            "clean_name",
            "clean_language",
            "clean_action",
            "clean_reason",
            "session_slot",
            "clean_phone",
            "call_outcome",
            "comment",
            "reassigned_from",
        ]
        st.dataframe(view_df[overview_cols], use_container_width=True, hide_index=True, height=460)


# ==============================================================================
# TAB 3: CALLER QUEUES (PREMIUM SUMMARY MATRIX + COMPACT TABLE + DETAIL VIEW)
# ==============================================================================
with tabs[2]:
    adf = st.session_state.get("assigned_df")
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        st.markdown("### Caller Assignment & Language Summary")
        st.caption("Har caller ka Total Assigned, Done, Pending aur Language-wise count ek hi premium table mein:")

        # Build premium caller x language matrix table
        caller_order = [str(r.caller) for r in st.session_state["callers_df"].itertuples()]
        if "Unassigned" in adf["assigned_caller"].values:
            caller_order.append("Unassigned")

        summary_records = []
        for cname in caller_order:
            sub = adf[adf["assigned_caller"] == cname]
            tot = len(sub)
            dn = int(sub["call_outcome"].isin(DONE_OUTCOMES).sum())
            pd_cnt = tot - dn
            lang_counts = sub["resolved_language"].value_counts().to_dict()
            lang_str = ", ".join(f"{k}: {v}" for k, v in lang_counts.items()) if lang_counts else "-"
            c_info = st.session_state["callers_df"][st.session_state["callers_df"]["caller"] == cname]
            avail_txt = str(c_info.iloc[0]["availability"]) if not c_info.empty else "Active"
            summary_records.append(
                {
                    "Caller": cname,
                    "Status": avail_txt,
                    "Total": tot,
                    "Done": dn,
                    "Pending": pd_cnt,
                    "Languages Assigned": lang_str,
                }
            )

        matrix_df = pd.DataFrame(summary_records)
        styled_matrix = (
            matrix_df.style.set_properties(
                **{
                    "background-color": "#FFFFFF",
                    "color": "#1E293B",
                    "border-color": "#E2E8F0",
                    "font-size": "13px",
                }
            )
            .set_table_styles(
                [
                    {
                        "selector": "th",
                        "props": [
                            ("background-color", "#0F4C5C"),
                            ("color", "#FFFFFF"),
                            ("font-weight", "600"),
                            ("border-color", "#0F4C5C"),
                            ("padding", "8px 12px"),
                        ],
                    },
                    {
                        "selector": "td",
                        "props": [("padding", "8px 12px")],
                    },
                ]
            )
            .background_gradient(subset=["Total"], cmap="Teal")
            .format({"Total": "{:d}", "Done": "{:d}", "Pending": "{:d}"})
        )
        st.dataframe(styled_matrix, use_container_width=True, hide_index=True)

        st.markdown("---")
        selected_caller = st.radio(
            "Select Caller Queue",
            options=caller_order,
            horizontal=True,
            key="caller_queue_selector",
        )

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

        # Quick filter inside caller queue
        qf1, qf2, qf3 = st.columns([1.1, 1.1, 1.8])
        with qf1:
            q_act_filter = st.multiselect(
                "Filter Final Action",
                options=sorted(q_df["clean_action"].unique()),
                default=[],
                key=f"q_act_{selected_caller}",
            )
        with qf2:
            q_lang_filter = st.multiselect(
                "Filter Language",
                options=sorted(q_df["resolved_language"].unique()),
                default=[],
                key=f"q_lang_{selected_caller}",
            )
        with qf3:
            q_search = st.text_input(
                "Search Identifier / Patient Name",
                key=f"q_search_{selected_caller}",
            )

        disp_df = q_df.copy()
        if q_act_filter:
            disp_df = disp_df[disp_df["clean_action"].isin(q_act_filter)]
        if q_lang_filter:
            disp_df = disp_df[disp_df["resolved_language"].isin(q_lang_filter)]
        if q_search.strip():
            qs = q_search.strip().lower()
            disp_df = disp_df[
                disp_df["clean_identifier"].str.lower().str.contains(qs, na=False)
                | disp_df["clean_name"].str.lower().str.contains(qs, na=False)
            ]

        # Premium editable queue table with required columns + Final Action Reason + Call Outcome + Comment
        st.markdown("#### Caller Queue (Premium Editable Table)")
        st.caption("Table mein seedha `Call Outcome` aur `Comment` edit karke **Save Table Changes** dabaa sakti ho:")

        editor_source = disp_df[
            [
                "row_uid",
                "clean_identifier",
                "clean_name",
                "resolved_language",
                "clean_action",
                "clean_reason",
                "session_slot",
                "clean_phone",
                "call_outcome",
                "comment",
            ]
        ].rename(
            columns={
                "clean_identifier": "Identifier",
                "clean_name": "Patient Name",
                "resolved_language": "Language",
                "clean_action": "Final Action",
                "clean_reason": "Final Action Reason",
                "session_slot": "Session / Slot",
                "clean_phone": "Phone",
                "call_outcome": "Call Outcome",
                "comment": "Comment",
            }
        )

        edited_queue = st.data_editor(
            editor_source,
            use_container_width=True,
            hide_index=True,
            height=320,
            disabled=[
                "row_uid",
                "Identifier",
                "Patient Name",
                "Language",
                "Final Action",
                "Final Action Reason",
                "Session / Slot",
                "Phone",
            ],
            column_config={
                "row_uid": None,
                "Identifier": st.column_config.TextColumn("Identifier", width="small"),
                "Patient Name": st.column_config.TextColumn("Patient Name", width="medium"),
                "Language": st.column_config.TextColumn("Language", width="small"),
                "Final Action": st.column_config.TextColumn("Final Action", width="medium"),
                "Final Action Reason": st.column_config.TextColumn("Final Action Reason", width="large"),
                "Session / Slot": st.column_config.TextColumn("Session / Slot", width="medium"),
                "Phone": st.column_config.TextColumn("Phone", width="small"),
                "Call Outcome": st.column_config.SelectboxColumn(
                    "Call Outcome",
                    options=CALL_OUTCOMES,
                    required=True,
                    width="medium",
                ),
                "Comment": st.column_config.TextColumn("Comment", width="large"),
            },
            key=f"queue_editor_{selected_caller}",
        )

        if st.button("Save Table Changes", type="primary", key=f"save_tbl_{selected_caller}"):
            saved_n = 0
            orig_map = {r.row_uid: r for r in disp_df.itertuples()}
            for er in edited_queue.itertuples():
                uid = er.row_uid
                orig = orig_map.get(uid)
                if orig is None:
                    continue
                new_out = str(er._9 or "Pending")
                new_cmt = str(er.Comment or "").strip()
                if new_out != str(orig.call_outcome) or new_cmt != str(orig.comment or "").strip():
                    save_call_log(
                        row_uid=uid,
                        identifier=str(orig.clean_identifier),
                        assigned_caller=str(orig.assigned_caller),
                        reassigned_from=str(getattr(orig, "reassigned_from", "") or ""),
                        call_outcome=new_out,
                        comment=new_cmt,
                        next_call_date=str(getattr(orig, "next_call_date", "") or ""),
                        db_path=DB_PATH,
                    )
                    saved_n += 1
            if saved_n > 0:
                _run_assignment(force_fresh=False)
                st.success(f"Updated {saved_n} queue row(s)!")
                st.rerun()
            else:
                st.info("No outcome/comment changes detected in table.")

        st.markdown("---")
        st.markdown("#### Inspect Complete 25-Field Identifier Context")
        if disp_df.empty:
            st.caption("No matching records in current filter.")
        else:
            row_options = {
                f"{r.clean_identifier} — {r.clean_name} [{r.clean_action}]": r.row_uid
                for r in disp_df.itertuples()
            }
            picked_label = st.selectbox(
                "Select Identifier to Inspect Full Details",
                options=list(row_options.keys()),
                key=f"pick_row_{selected_caller}",
            )
            picked_uid = row_options[picked_label]
            rec_row = adf[adf["row_uid"] == picked_uid].iloc[0]

            st.markdown("<div class='detail-box'>", unsafe_allow_html=True)
            st.markdown(
                f"**Identifier:** `{rec_row['clean_identifier']}` &nbsp;|&nbsp; "
                f"**Patient:** {rec_row['clean_name']} &nbsp;|&nbsp; "
                f"**Language:** `{rec_row['resolved_language']}`",
            )
            st.markdown(
                f"{render_action_badge(str(rec_row['clean_action']))} "
                f"**Reason:** {rec_row['clean_reason']}",
                unsafe_allow_html=True,
            )
            st.markdown("---")
            all_25_dict = {col: rec_row.get(col, "") for col in EXPECTED_25_COLUMNS}
            ctx_df = pd.DataFrame(
                [{"Field": k, "Value": "" if pd.isna(v) else str(v)} for k, v in all_25_dict.items()]
            )
            st.dataframe(ctx_df, use_container_width=True, hide_index=True, height=300)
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
                use_container_width=True,
                hide_index=True,
                height=240,
            )
            if st.button("Yes, Uniformly Assign", type="primary"):
                reassigned_df, moved_cnt = apply_uniform_reassignment(adf, callers_cur)
                st.session_state["assigned_df"] = reassigned_df
                for r in reassigned_df.itertuples():
                    if str(r.reassigned_from or "").strip():
                        save_call_log(
                            row_uid=r.row_uid,
                            identifier=str(r.clean_identifier),
                            assigned_caller=str(r.assigned_caller),
                            reassigned_from=str(r.reassigned_from),
                            call_outcome=str(r.call_outcome),
                            comment=str(r.comment),
                            next_call_date=str(r.next_call_date),
                            db_path=DB_PATH,
                        )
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
            st.plotly_chart(fig, use_container_width=True)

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
                    use_container_width=True,
                    hide_index=True,
                    height=340,
                )


# ==============================================================================
# TAB 6: EXPORT REPORT
# ==============================================================================
with tabs[5]:
    adf = st.session_state.get("assigned_df")
    dups_df = st.session_state.get("duplicates_df", pd.DataFrame())
    if adf is None or adf.empty:
        st.info("Please upload an Excel workbook in **Tab 1: Upload & Caller Setup** first.")
    else:
        st.subheader("Download Final Reports")
        st.caption("Export consolidated workbook (`All_Assigned_Calls`, `Caller_Summary`, `Duplicate_IDs`) or caller-wise ZIP.")

        col_ex1, col_ex2 = st.columns(2)
        with col_ex1:
            excel_bytes = build_excel_export(adf, st.session_state["callers_df"], dups_df)
            st.download_button(
                label="Download Consolidated Excel (.xlsx)",
                data=excel_bytes,
                file_name="Daily_CT_Assigned_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
        with col_ex2:
            zip_bytes = build_caller_zip_export(adf)
            st.download_button(
                label="Download Caller-Wise Queues (.zip)",
                data=zip_bytes,
                file_name="Caller_Queues_Bundle.zip",
                mime="application/zip",
            )
