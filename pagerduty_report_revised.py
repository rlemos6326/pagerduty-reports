#!/usr/bin/env python3
"""PagerDuty operational incident report (MTTA/MTTR, noise filtering, Excel export) - revised.

Same report and options as pagerduty_report.py (which is left unchanged), plus:
  - test incidents removed
  - alert names repaired (site tags, [FIRING:n], ticket IDs, Border Router sites)
  - UNKNOWN datacenters recovered from the incident title and, when needed, the alert body
  - acknowledgements read per incident instead of fetching every log entry in the account

Usage:
  PAGERDUTY_API_TOKEN=... python3 pagerduty_report_revised.py                       # interactive menu
  PAGERDUTY_API_TOKEN=... python3 pagerduty_report_revised.py --month 2026-01
  PAGERDUTY_API_TOKEN=... python3 pagerduty_report_revised.py --quarter 2026-Q1
  PAGERDUTY_API_TOKEN=... python3 pagerduty_report_revised.py --start 2026-01-01 --end 2026-01-31
  PAGERDUTY_API_TOKEN=... python3 pagerduty_report_revised.py --previous-month
  PAGERDUTY_API_TOKEN=... python3 pagerduty_report_revised.py --month 2026-01 --no-body-recovery
"""
import argparse
import calendar
import json
import logging
import os
import re
import sys
from collections import deque
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone

import numpy as np
import pandas as pd
import requests
from openpyxl.styles import Alignment
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("pagerduty_report_revised")

# ==========================================
# CONFIGURATION
# ==========================================
API_BASE = "https://api.pagerduty.com"
PAGE_LIMIT = 100
MAX_OFFSET = 10000  # PagerDuty classic pagination cap (offset + limit)
DEFAULT_WORKERS = 8
DEFAULT_CHUNK_DAYS = 2

TARGET_SERVICE_IDS = [
    "PKMW8SO", "PR16VUE", "POTN9EO", "PKD6VCZ", "P00IV7I",
    "PD8KC5Z", "PIQGZI8", "P3UZFO4", "PTPBA0V",
]
FLOOD_BYPASS_SERVICE = "PKMW8SO"  # exempt from flood flagging and cleansed MTTR

BLIP_THRESHOLD, BLIP_WINDOW = 15, pd.Timedelta(minutes=5)
FLOOD_THRESHOLD, FLOOD_WINDOW = 75, pd.Timedelta(minutes=1)  # flood when count > threshold
CLEANSED_MTTR_MAX_MINUTES = 26000 / 60

HOSTNAME_RE = r"\b(?P<hardware>h|os|bs)\d+-(?P<datacenter>[a-zA-Z0-9]+)\b"
ALERT_CLEAN_RE = r"^(.*?)(?:\s+-\s+affecting|\s+affecting|\s+component=|\s+in\s+[a-z]{3}\d|\.linode\.com|\s+osd\.\d+)"
HARDWARE_MAPPING = {"h": "Compute Host", "os": "Object Storage", "bs": "Block Storage"}
ALERT_NAME_RE = r"^\s*\[(?P<bracket>[^\]]+)\]"
COMPONENT_LABEL_RE = r"component=\"?(?P<component>[A-Za-z0-9_-]+)\"?"
# First match wins; matched against the alert name only (titles contain hostnames like "linode").
AFFECTED_RESOURCE_RULES = [
    ("Network", r"ddos|network|bgp|packet|bps|pps|link|latency|unreachable"),
    ("Disk / Storage", r"osd|ceph|disk|smart|raid|nvme|ssd|filesystem|inode"),
    ("Memory", r"swap|memory|dimm|\becc|oom"),
    ("CPU", r"cpu|thermal|throttl"),
    ("Power / Cooling", r"power|psu|pdu|fan|temperature"),
    ("Software / Config", r"highstate|checkin|check-in|statusd|status0|salt|puppet"),
]
DEFAULT_RESOURCE = "Other"
DEFAULT_COMPONENT = "Unknown"
DEFAULT_HARDWARE = "Other / Virtual"
DEFAULT_DC = "UNKNOWN"

COMPONENT_HARDWARE = {"hosts": "Compute Host", "blockstorage": "Block Storage", "objectstorage": "Object Storage"}
TICKET_ID_RE = re.compile(r"\s*\(B-[A-Z0-9]+-[A-Z0-9]+\)\s*$")
FIRING_RE = re.compile(r"^\s*\[(?:FIRING|RESOLVED)(?::\d+)?\]\s*(.*)$", re.IGNORECASE)
LOC_SUFFIX_RE = re.compile(r"\s*\([^()]*\bloc\)\s*$")
SITE_TAG_RE = re.compile(r"^\s*\[[a-z][a-z-]{2,}\]")  # lowercase-only first bracket is a site, not an alert name
BORDER_ROUTER_RE = re.compile(r"(?i)\b(flow from) [a-z]{3}0?\d( Border Router)")
BORDER_ROUTER_DC_RE = re.compile(r"(?i)\bflow from ([a-z]{3})0?(\d)\b")
URL_RE = re.compile(r"https?://[^\s\"\\]+")

ISO_FMT = "%Y-%m-%dT%H:%M:%SZ"


# ==========================================
# TIME RANGE SELECTION
# ==========================================
def utc_now() -> datetime:
    return datetime.now(timezone.utc)


def month_range(year: int, month: int) -> tuple:
    last = calendar.monthrange(year, month)[1]
    start = datetime(year, month, 1, tzinfo=timezone.utc)
    end = datetime(year, month, last, 23, 59, 59, tzinfo=timezone.utc)
    return start, end, f"{start.strftime('%B')}_{year}"


def previous_month_range() -> tuple:
    first_of_this_month = utc_now().replace(day=1)
    prev = first_of_this_month - timedelta(days=1)
    return month_range(prev.year, prev.month)


def quarter_range(year: int, quarter: int) -> tuple:
    if quarter not in (1, 2, 3, 4):
        raise ValueError("Quarter must be between 1 and 4.")
    start_m, end_m = 3 * quarter - 2, 3 * quarter
    start = datetime(year, start_m, 1, tzinfo=timezone.utc)
    end = month_range(year, end_m)[1]
    return start, end, f"Q{quarter}_{year}"


def custom_range(start_str: str, end_str: str) -> tuple:
    start = datetime.strptime(start_str, "%Y-%m-%d").replace(tzinfo=timezone.utc)
    end = datetime.strptime(end_str, "%Y-%m-%d").replace(hour=23, minute=59, second=59, tzinfo=timezone.utc)
    if end < start:
        raise ValueError("End date is before start date.")
    return start, end, f"Custom_{start:%Y%m%d}_to_{end:%Y%m%d}"


def prompt_time_range() -> tuple:
    print("\n" + "=" * 50)
    print(" PAGERDUTY INCIDENT REPORTING - TIME RANGE MENU ")
    print("=" * 50)
    print("1. Previous Calendar Month (Default)")
    print("2. Specific Month & Year")
    print("3. Specific Quarter")
    print("4. Custom Date Range (YYYY-MM-DD)")
    print("=" * 50)
    choice = input("Select an option (1-4) [Default: 1]: ").strip() or "1"
    year_default = utc_now().year
    try:
        if choice == "1":
            return previous_month_range()
        if choice == "2":
            year = int(input(f"Year [{year_default}]: ").strip() or year_default)
            return month_range(year, int(input("Month (1-12): ").strip()))
        if choice == "3":
            year = int(input(f"Year [{year_default}]: ").strip() or year_default)
            return quarter_range(year, int(input("Quarter (1-4): ").strip()))
        if choice == "4":
            return custom_range(input("Start (YYYY-MM-DD): ").strip(), input("End (YYYY-MM-DD): ").strip())
        print("[!] Invalid choice. Defaulting to previous calendar month.")
    except ValueError as e:
        print(f"[!] Invalid input ({e}). Falling back to previous calendar month.")
    return previous_month_range()


def time_range_from_args(args) -> tuple:
    if args.previous_month:
        return previous_month_range()
    if args.month:
        year, month = args.month.split("-")
        return month_range(int(year), int(month))
    if args.quarter:
        year, quarter = args.quarter.upper().split("-Q")
        return quarter_range(int(year), int(quarter))
    if args.start and args.end:
        return custom_range(args.start, args.end)
    return prompt_time_range()


# ==========================================
# DATA EXTRACTION (concurrent, retrying)
# ==========================================
class PaginationLimitReached(Exception):
    """A window holds more records than PagerDuty can paginate."""


def build_session(api_token: str, workers: int) -> requests.Session:
    session = requests.Session()
    session.headers.update({
        "Authorization": f"Token token={api_token}",
        "Accept": "application/vnd.pagerduty+json;version=2",
        "Content-Type": "application/json",
    })
    retry = Retry(
        total=6, backoff_factor=1.0, status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",), respect_retry_after_header=True,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=workers, pool_maxsize=workers)
    session.mount("https://", adapter)
    return session


def paginate(session: requests.Session, path: str, params: dict, key: str) -> list:
    """Fetches every page for one window; raises PaginationLimitReached at the offset cap."""
    items, offset = [], 0
    while True:
        response = session.get(f"{API_BASE}{path}", params={**params, "limit": PAGE_LIMIT, "offset": offset}, timeout=30)
        response.raise_for_status()
        data = response.json()
        items.extend(data.get(key, []))
        if not data.get("more"):
            return items
        offset += PAGE_LIMIT
        if offset >= MAX_OFFSET:
            raise PaginationLimitReached()


def fetch_window(session, path: str, params: dict, key: str, start: datetime, end: datetime) -> list:
    """Fetches a window, recursively halving it if it exceeds the pagination cap."""
    window_params = {**params, "since": start.strftime(ISO_FMT), "until": end.strftime(ISO_FMT), "time_zone": "UTC"}
    try:
        return paginate(session, path, window_params, key)
    except PaginationLimitReached:
        if (end - start).total_seconds() <= 2:
            raise RuntimeError(f"{path}: window {start} to {end} exceeds {MAX_OFFSET} records and cannot be split.")
        mid = (start + (end - start) / 2).replace(microsecond=0)
        log.warning("%s window %s to %s hit the cap; splitting.", path, start.strftime(ISO_FMT), end.strftime(ISO_FMT))
        return (fetch_window(session, path, params, key, start, mid)
                + fetch_window(session, path, params, key, mid, end))


def chunk_windows(start: datetime, end: datetime, chunk_days: int) -> list:
    windows, current = [], start
    while current < end:
        nxt = min(current + timedelta(days=chunk_days), end)
        windows.append((current, nxt))
        current = nxt
    return windows


def fetch_all(session, path, params, key, windows, workers) -> list:
    with ThreadPoolExecutor(max_workers=workers) as pool:
        results = pool.map(lambda w: fetch_window(session, path, params, key, *w), windows)
        return [item for batch in results for item in batch]


def fetch_incidents(session, start, end, service_ids, chunk_days, workers) -> list:
    windows = chunk_windows(start, end, chunk_days)
    log.info("Fetching %d windows of %d day(s) with %d workers", len(windows), chunk_days, workers)

    incident_params = {"statuses[]": "resolved"}
    if service_ids:
        incident_params["service_ids[]"] = service_ids
    incidents = fetch_all(session, "/incidents", incident_params, "incidents", windows, workers)

    seen, unique = set(), []
    for inc in incidents:
        if inc["id"] not in seen:
            seen.add(inc["id"])
            unique.append(inc)
    log.info("Fetched %d unique incidents", len(unique))
    return unique


def fetch_acks(session, incident_ids: list, workers: int) -> pd.Series:
    """Earliest acknowledgement per incident, read from each incident's own (small) log instead of
    paging through every log entry in the account. Resolved incidents lose their acknowledgements, so MTTA
    comes from log entries."""
    def one(item):
        idx, inc_id = item
        if idx and idx % 1000 == 0:
            log.info("Acknowledgements: %d/%d incidents checked", idx, len(incident_ids))
        resp = session.get(f"{API_BASE}/incidents/{inc_id}/log_entries",
                           params={"is_overview": "true", "limit": PAGE_LIMIT, "time_zone": "UTC"}, timeout=30)
        resp.raise_for_status()
        times = [e["created_at"] for e in resp.json().get("log_entries", [])
                 if e.get("type") == "acknowledge_log_entry" and e.get("created_at")]
        return inc_id, min(times) if times else None

    with ThreadPoolExecutor(max_workers=workers) as pool:
        results = list(pool.map(one, enumerate(incident_ids)))
    return pd.Series({i: t for i, t in results if t}, dtype="object")  # ISO strings


def apply_acks(df: pd.DataFrame, acks: pd.Series) -> None:
    # acks holds ISO strings; an empty datetime Series cannot be used with Series.map in some pandas versions
    df["acknowledged_at"] = pd.to_datetime(df["incident_id"].map(acks.to_dict()), utc=True)
    df["mtta_minutes"] = ((df["acknowledged_at"] - df["created_at"]).dt.total_seconds() / 60).clip(lower=0)


# ==========================================
# PARSING
# ==========================================
def parse_incidents(incidents: list) -> pd.DataFrame:
    df = pd.DataFrame({
        "incident_id": [i["id"] for i in incidents],
        "service_id": [(i.get("service") or {}).get("id", "UNKNOWN") for i in incidents],
        "severity_urgency": [(i.get("urgency") or "unknown").upper() for i in incidents],
        "created_at": pd.to_datetime([i["created_at"] for i in incidents], utc=True),
        "resolved_at": pd.to_datetime([i.get("resolved_at") for i in incidents], utc=True),
        "title": [(i.get("title") or "").strip() for i in incidents],
    })
    # Filled in by apply_acks once noise has been flagged; unacknowledged incidents stay NaN and are ignored in averages
    df["acknowledged_at"] = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns, UTC]")
    df["mtta_minutes"] = np.nan
    df["mttr_minutes"] = ((df["resolved_at"] - df["created_at"]).dt.total_seconds() / 60).clip(lower=0)
    host = df["title"].str.extract(HOSTNAME_RE)
    df["hardware_type"] = host["hardware"].map(HARDWARE_MAPPING).fillna(DEFAULT_HARDWARE)
    df["datacenter"] = host["datacenter"].str.upper().fillna(DEFAULT_DC)

    alert = df["title"].str.extract(ALERT_CLEAN_RE, flags=re.IGNORECASE)[0].fillna(df["title"])
    alert = (alert.str.strip().str.rstrip(" -_:")
             .str.replace(r"\nproduction\n.*", "", regex=True, flags=re.IGNORECASE)
             .str.replace(r"\[[a-z]{3}\d+\].*", "", regex=True, flags=re.IGNORECASE)
             .str.strip())
    df["alert_description"] = alert.where(alert != "", "Unknown Alert Type")

    bracket = df["title"].str.extract(ALERT_NAME_RE)["bracket"]
    df["alert_name"] = bracket.fillna(df["alert_description"])
    df["monitoring_component"] = (df["title"].str.extract(COMPONENT_LABEL_RE, flags=re.IGNORECASE)["component"]
                                  .str.lower().fillna(DEFAULT_COMPONENT))

    searchable = df["alert_name"].str.lower()
    df["affected_resource"] = DEFAULT_RESOURCE
    for resource, pattern in reversed(AFFECTED_RESOURCE_RULES):  # reversed so earlier rules overwrite later ones
        df.loc[searchable.str.contains(pattern, regex=True), "affected_resource"] = resource
    return df


# ==========================================
# FIXES APPLIED AFTER PARSING
# ==========================================
def clean_alert_name(title: str, name: str) -> str:
    """Repairs alert names that parse_incidents misreads from the title."""
    t = TICKET_ID_RE.sub("", title)
    m = FIRING_RE.match(t)
    if m:
        new = LOC_SUFFIX_RE.sub("", m.group(1)).strip()
    elif SITE_TAG_RE.match(t):
        rest = t[t.index("]") + 1:].strip()
        if rest.startswith("-"):
            rest = rest[1:].strip()
        elif " - " in rest:
            rest = rest.split(" - ", 1)[1].strip()
        new = re.sub(r"\s+packet loss to\s*$", "", rest)
    else:
        new = TICKET_ID_RE.sub("", name)
    new = BORDER_ROUTER_RE.sub(r"\1 <site>\2", new)
    return re.sub(r"\s+", " ", new).strip() or name


def recover_datacenters(df: pd.DataFrame) -> int:
    """Re-attributes UNKNOWN incidents whose title holds a known datacenter code (e.g. storage1-maa1, 'in maa1',
    'cpc1-ord2', 'from sea01 Border Router'). HOSTNAME_RE only understands h/os/bs hosts."""
    unknown = df["datacenter"] == DEFAULT_DC
    df["datacenter_source"] = np.where(unknown, "unresolved", "hostname")
    known = sorted({d for d in df["datacenter"].unique() if re.fullmatch(r"[A-Z]{3}\d", str(d))})
    if not known or not unknown.any():
        return 0
    titles = df.loc[unknown, "title"]
    border = titles.str.extract(BORDER_ROUTER_DC_RE)
    border_code = (border[0] + border[1]).str.upper()
    border_code = border_code.where(border_code.isin(known))
    title_code = titles.str.extract(r"(?i)\b(" + "|".join(known) + r")\b")[0].str.upper()
    found = border_code.fillna(title_code).dropna()
    df.loc[found.index, "datacenter"] = found
    df.loc[found.index, "datacenter_source"] = "title"
    mapped = df.loc[found.index].query("hardware_type == @DEFAULT_HARDWARE")["monitoring_component"] \
        .map(COMPONENT_HARDWARE).dropna()
    df.loc[mapped.index, "hardware_type"] = mapped
    return len(found)


def fetch_alert_texts(session, incident_ids: list, workers: int) -> dict:
    """incident_id -> alert payload text with URLs removed (URLs name the monitoring host, e.g.
    prometheus1.sea1.linode.com, not the affected site). None for incidents without alerts."""
    def one(item):
        idx, inc_id = item
        if idx and idx % 1000 == 0:
            log.info("Alert bodies: %d/%d incidents checked", idx, len(incident_ids))
        alerts, offset = [], 0
        while True:
            resp = session.get(f"{API_BASE}/incidents/{inc_id}/alerts",
                               params={"limit": PAGE_LIMIT, "offset": offset}, timeout=30)
            resp.raise_for_status()
            body = resp.json()
            alerts += body.get("alerts", [])
            if not body.get("more"):
                break
            offset += PAGE_LIMIT
        return inc_id, (URL_RE.sub(" ", json.dumps(alerts)) if alerts else None)

    with ThreadPoolExecutor(max_workers=workers) as pool:
        return dict(pool.map(one, enumerate(incident_ids)))


def datacenters_in_text(text: str, known: list) -> set:
    """Distinct known datacenter codes in text, tolerating a zero-padded number (sea01 -> SEA1) but not longer
    tokens (sea10, xsea1)."""
    alt = "|".join(re.escape(c[:-1].lower()) + "0?" + re.escape(c[-1]) for c in known)
    canon = {re.sub(r"0(?=\d$)", "", c.lower()): c for c in known}
    found = re.findall(r"(?<![a-z0-9])(" + alt + r")(?![0-9])", text, flags=re.IGNORECASE)
    return {canon[re.sub(r"0(?=\d$)", "", f.lower())] for f in found}


def recover_datacenters_from_bodies(df: pd.DataFrame, texts: dict) -> dict:
    """Sets the datacenter of UNKNOWN incidents whose alert body names exactly one known datacenter. Incidents
    with no code or several different codes stay UNKNOWN. Looked up by incident_id, so no rows are added."""
    unknown = df.index[df["datacenter"] == DEFAULT_DC]
    known = sorted({d for d in df["datacenter"].unique() if re.fullmatch(r"[A-Z]{3}\d", str(d))})
    stats = {"checked": len(unknown), "recovered": 0, "ambiguous": 0, "no_alert": 0}
    if not known:
        return stats
    chosen = {}
    for idx in unknown:
        text = texts.get(df.at[idx, "incident_id"])
        if text is None:
            stats["no_alert"] += 1
            continue
        codes = datacenters_in_text(text, known)
        if len(codes) == 1:
            chosen[idx] = next(iter(codes))
        elif len(codes) > 1:
            stats["ambiguous"] += 1
    if chosen:
        idxs = pd.Index(list(chosen))
        df.loc[idxs, "datacenter"] = pd.Series(chosen)
        df.loc[idxs, "datacenter_source"] = "alert_body"
        mapped = df.loc[idxs].query("hardware_type == @DEFAULT_HARDWARE")["monitoring_component"] \
            .map(COMPONENT_HARDWARE).dropna()
        df.loc[mapped.index, "hardware_type"] = mapped
    stats["recovered"] = len(chosen)
    return stats


def normalize(df: pd.DataFrame) -> tuple:
    """Removes test incidents, repairs alert names and recovers datacenters from titles. Returns (frame, stats)."""
    test = df["title"].str.fullmatch(r"(?i)\s*test\s*") | df["title"].str.contains(r"(?i)\btest ticket\b")
    df = df[~test].reset_index(drop=True)

    new_names = pd.Series([clean_alert_name(t, n) for t, n in zip(df["title"], df["alert_name"])], index=df.index)
    changed = new_names != df["alert_name"]
    df["alert_name"] = new_names
    df.loc[changed, "alert_description"] = new_names[changed]

    searchable = df["alert_name"].str.lower()
    df["affected_resource"] = DEFAULT_RESOURCE
    for resource, pattern in reversed(AFFECTED_RESOURCE_RULES):
        df.loc[searchable.str.contains(pattern, regex=True), "affected_resource"] = resource

    recovered = recover_datacenters(df)
    return df, {"test": int(test.sum()), "renamed": int(changed.sum()), "recovered": recovered}


# ==========================================
# NOISE DETECTION (fully vectorized)
# ==========================================
def trigger_times(times: np.ndarray, window: pd.Timedelta, min_count: int) -> np.ndarray:
    """Timestamps t whose trailing window (t - window, t] holds at least min_count events."""
    inside = np.searchsorted(times, times, side="right") - np.searchsorted(times, times - window.to_timedelta64(), side="right")
    return times[inside >= min_count]


def rows_near_triggers(times: np.ndarray, triggers: np.ndarray, window: pd.Timedelta) -> np.ndarray:
    """Flags rows whose timestamp t has a trigger within [t, t + window]."""
    if len(triggers) == 0:
        return np.zeros(len(times), dtype=bool)
    idx = np.searchsorted(triggers, times, side="left")
    flagged = np.zeros(len(times), dtype=bool)
    valid = idx < len(triggers)
    flagged[valid] = triggers[idx[valid]] <= times[valid] + window.to_timedelta64()
    return flagged


def flag_noise(df: pd.DataFrame) -> pd.DataFrame:
    df = df.sort_values("created_at").reset_index(drop=True)
    df["is_blip"] = False
    df["is_flood"] = False
    for dc, group in df.groupby("datacenter"):
        if dc == DEFAULT_DC:
            continue
        times = group["created_at"].dt.tz_convert("UTC").dt.tz_localize(None).to_numpy()
        blips = rows_near_triggers(times, trigger_times(times, BLIP_WINDOW, BLIP_THRESHOLD), BLIP_WINDOW)
        floods = rows_near_triggers(times, trigger_times(times, FLOOD_WINDOW, FLOOD_THRESHOLD + 1), FLOOD_WINDOW)
        df.loc[group.index, "is_blip"] = blips
        df.loc[group.index, "is_flood"] = floods & (group["service_id"] != FLOOD_BYPASS_SERVICE).to_numpy()
    return df


# ==========================================
# ANALYTICS
# ==========================================
def summarize(frame: pd.DataFrame, by: str, count_name: str, sort_by: str, ascending: bool = False) -> pd.DataFrame:
    out = frame.groupby(by).agg(
        **{count_name: ("incident_id", "count")},
        mean_mtta_minutes=("mtta_minutes", "mean"),
        mean_mttr_minutes=("mttr_minutes", "mean"),
    ).reset_index().sort_values(sort_by, ascending=ascending)
    return out.round({"mean_mtta_minutes": 2, "mean_mttr_minutes": 2})


def mean_or_zero(series: pd.Series) -> float:
    value = series.mean(skipna=True)
    return 0 if pd.isna(value) else round(value, 2)


METHOD_SHEET = "How Extra Sheets Were Built"


def methodology_sheet() -> pd.DataFrame:
    rows = [
        ("Overview", "Scope", "Explains the three sheets added to this report: 'Metrics by Affected Resource', 'Metrics by Component' and 'Pivot - Resource by Alert'. All three are built from the same cleansed incidents as 'Raw Cleansed Data' (blips and alert floods already removed), so their totals equal 'Valid Core Operational Incidents' on the Executive Summary."),
        ("Overview", "Why they exist", "PagerDuty has no field for the failed hardware component (disk, RAM, PSU...). These sheets infer a category from the alert text, so they show what the alert is about, not a confirmed root cause."),
        ("Step 1", "alert_name (new column)", "If the incident title starts with a bracketed tag, e.g. '[CephOSDDown][production][mad2] ...', alert_name is the first bracket ('CephOSDDown'). Otherwise it is the existing alert_description, which is the title with 'affecting ...', hostnames, 'component=' and 'in <site>' text stripped off."),
        ("Step 2", "monitoring_component (new column)", "Taken from the Prometheus label component=\"xxx\" in the title (e.g. 'hosts', 'blockstorage'), lower-cased. Titles with no such label get 'Unknown'. This is the monitoring system's own grouping, not a hardware part."),
        ("Step 3", "affected_resource (new column)", "alert_name is lower-cased and tested against keyword rules in this order; the first rule that matches wins: Network (ddos, network, bgp, packet, bps, pps, link, latency, unreachable); Disk / Storage (osd, ceph, disk, smart, raid, nvme, ssd, filesystem, inode); Memory (swap, memory, dimm, ecc, oom); CPU (cpu, thermal, throttl); Power / Cooling (power, psu, pdu, fan, temperature); Software / Config (highstate, checkin, check-in, statusd, status0, salt, puppet). No match gives 'Other'."),
        ("Step 3", "Why alert_name only", "Matching on the full title caused false hits, e.g. 'linode' in hostnames matched 'inode' and was labelled Disk. Only the alert name is searched to avoid this."),
        ("Sheet", "Metrics by Affected Resource", "Group the cleansed incidents by affected_resource. Columns: incident_count = number of incidents; mean_mtta_minutes = average minutes to acknowledge; mean_mttr_minutes = average minutes to resolve (both rounded to 2 decimals). Sorted by incident_count, highest first."),
        ("Sheet", "Metrics by Component", "Same calculation, grouped by monitoring_component instead (hosts, blockstorage, Unknown, ...)."),
        ("Sheet", "Pivot - Resource by Alert", "Pivot of the cleansed incidents: one row per alert_name, one column per affected_resource, cell = incident count. The 'Total' column is the row sum and the 'Total' row is the column sum (grand total at the bottom right). Rows are sorted by Total, highest first, so the 'Total' row sits at the top."),
        ("Caveats", "Keyword based", "Categories come from words in the alert name. Alerts with unfamiliar names land in 'Other'; adjust AFFECTED_RESOURCE_RULES in pagerduty_report_revised.py to refine."),
        ("Caveats", "Not root cause", "An alert named HOSTPSUFailure is counted under Power / Cooling because of its name; PagerDuty does not say which part actually failed."),
        ("Caveats", "Disk / Storage", "Includes disk-space and Ceph OSD alerts as well as RAID/disk faults, so it is not purely hardware failures."),
    ]
    return pd.DataFrame(rows, columns=["Section", "Item", "Explanation"])


def build_report(df: pd.DataFrame, fix_stats: dict = None) -> dict:
    noise = df["is_blip"] | df["is_flood"]
    clean = df[~noise].copy()
    blips, floods = df[df["is_blip"]], df[df["is_flood"]]
    total, valid = len(df), len(clean)

    mtta_clean = clean[clean["severity_urgency"] != "LOW"]["mtta_minutes"]
    mttr_clean = clean[
        (clean["service_id"] != FLOOD_BYPASS_SERVICE)
        & (clean["mttr_minutes"] <= CLEANSED_MTTR_MAX_MINUTES)
        & (clean["severity_urgency"] != "LOW")
    ]["mttr_minutes"]

    summary = pd.DataFrame([
        ("Total Processed Incidents", total),
        ("Valid Core Operational Incidents", valid),
        ("Isolated Network Blips (5m window)", len(blips)),
        ("Isolated Alert Floods (>75/min)", len(floods)),
        ("Total Noise Reduction Efficiency", f"{(total - valid) / total * 100:.2f}%" if total else "0.00%"),
        ("Global Operational MTTA (Minutes)", mean_or_zero(clean["mtta_minutes"])),
        ("Global Operational MTTR (Minutes)", mean_or_zero(clean["mttr_minutes"])),
        ("Cleansed Operational MTTA (Minutes)", mean_or_zero(mtta_clean)),
        ("Cleansed Operational MTTR (Minutes)", mean_or_zero(mttr_clean)),
        ("Valid Incidents with UNKNOWN Datacenter", int((clean["datacenter"] == DEFAULT_DC).sum())),
        ("Valid Incidents Re-attributed from UNKNOWN (title)", int((clean["datacenter_source"] == "title").sum())),
        ("Valid Incidents Re-attributed from UNKNOWN (alert body)",
         int((clean["datacenter_source"] == "alert_body").sum())),
        ("Test Incidents Removed", (fix_stats or {}).get("test", 0)),
        ("Alert Names Repaired", (fix_stats or {}).get("renamed", 0)),
    ], columns=["Metric Description", "Value"])

    report = {"Executive Summary": summary}
    if valid:
        report["Pivot - DC Breakdown"] = clean.pivot_table(
            index="datacenter", columns="hardware_type", values="incident_id", aggfunc="count",
            fill_value=0, margins=True, margins_name="Total Incidents").reset_index()
        report["Pivot - Alert Breakdown"] = clean.pivot_table(
            index="alert_description", columns="severity_urgency", values="incident_id", aggfunc="count",
            fill_value=0, margins=True, margins_name="Total Alerts").reset_index().sort_values(
            "Total Alerts", ascending=False)
        report["Alert Frequency & Response"] = summarize(clean, "alert_description", "frequency_count", "frequency_count")
        report["Metrics by Severity"] = summarize(clean, "severity_urgency", "incident_count", "incident_count")
        report["MTTA & MTTR by Hardware"] = summarize(clean, "hardware_type", "incident_count", "mean_mttr_minutes")
        report["Metrics by Affected Resource"] = summarize(clean, "affected_resource", "incident_count", "incident_count")
        report["Metrics by Component"] = summarize(clean, "monitoring_component", "incident_count", "incident_count")
        report["Pivot - Resource by Alert"] = clean.pivot_table(
            index="alert_name", columns="affected_resource", values="incident_id", aggfunc="count",
            fill_value=0, margins=True, margins_name="Total").reset_index().sort_values("Total", ascending=False)
        report[METHOD_SHEET] = methodology_sheet()
    report["Raw Cleansed Data"] = clean.drop(columns=["is_blip", "is_flood"])
    report["Isolated Blip Incidents"] = blips.drop(columns=["is_flood"])
    report["Isolated Alert Floods"] = floods.drop(columns=["is_blip"])
    return report


# ==========================================
# EXCEL EXPORT
# ==========================================
def export_to_excel(report: dict, output_path: str) -> None:
    log.info("Writing workbook %s", output_path)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet, frame in report.items():
            frame = frame.copy()
            for col in frame.columns:
                if pd.api.types.is_datetime64_any_dtype(frame[col]) and frame[col].dt.tz is not None:
                    frame[col] = frame[col].dt.tz_convert("UTC").dt.tz_localize(None)
            frame.to_excel(writer, sheet_name=sheet, index=False)
            ws = writer.sheets[sheet]
            for idx, col in enumerate(frame.columns, start=1):
                longest = max([len(str(col))] + frame[col].astype(str).str.len().head(1000).tolist())
                ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = min(max(longest + 3, 14), 80)
            if sheet == METHOD_SHEET:
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")


# ==========================================
# MAIN
# ==========================================
def parse_args():
    p = argparse.ArgumentParser(description="Generate a PagerDuty operational incident report.")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--previous-month", action="store_true", help="Previous calendar month")
    g.add_argument("--month", metavar="YYYY-MM", help="Specific month")
    g.add_argument("--quarter", metavar="YYYY-Qn", help="Specific quarter, e.g. 2026-Q1")
    p.add_argument("--start", metavar="YYYY-MM-DD", help="Custom range start (use with --end)")
    p.add_argument("--end", metavar="YYYY-MM-DD", help="Custom range end (use with --start)")
    p.add_argument("--output-dir", default=".", help="Directory for the Excel report")
    p.add_argument("--workers", type=int, default=DEFAULT_WORKERS, help="Concurrent API requests")
    p.add_argument("--chunk-days", type=int, default=DEFAULT_CHUNK_DAYS, help="Days per fetch window")
    p.add_argument("--no-body-recovery", action="store_true",
                   help="Skip reading alert bodies to recover UNKNOWN datacenters (saves one API call per UNKNOWN incident)")
    return p.parse_args()


def main() -> int:
    api_token = os.getenv("PAGERDUTY_API_TOKEN")
    if not api_token:
        log.critical("PAGERDUTY_API_TOKEN environment variable is not set.")
        return 1

    args = parse_args()
    try:
        start, end, label = time_range_from_args(args)
        log.info("Reporting window: %s (%s to %s)", label, start.strftime(ISO_FMT), end.strftime(ISO_FMT))

        session = build_session(api_token, args.workers)
        incidents = fetch_incidents(session, start, end, TARGET_SERVICE_IDS, args.chunk_days, args.workers)
        if not incidents:
            log.info("No incidents found for the selected time range.")
            return 0

        df, fix_stats = normalize(parse_incidents(incidents))
        log.info("Fixes: %d test incidents removed, %d alert names repaired, %d datacenters re-attributed from titles",
                 fix_stats["test"], fix_stats["renamed"], fix_stats["recovered"])
        df = flag_noise(df)

        if not args.no_body_recovery:
            # Only UNKNOWN incidents are checked, after noise flagging (which skips UNKNOWN anyway).
            ids = df.loc[df["datacenter"] == DEFAULT_DC, "incident_id"].tolist()
            log.info("Reading alert bodies of %d UNKNOWN-datacenter incidents", len(ids))
            stats = recover_datacenters_from_bodies(df, fetch_alert_texts(session, ids, args.workers))
            log.info("Alert bodies: %d recovered, %d ambiguous (left UNKNOWN), %d without alerts",
                     stats["recovered"], stats["ambiguous"], stats["no_alert"])

        # Acknowledgements are only needed for incidents that survive noise filtering; blip/flood rows keep blank MTTA.
        keep_ids = df.loc[~(df["is_blip"] | df["is_flood"]), "incident_id"].tolist()
        log.info("Fetching acknowledgements for %d of %d incidents (noise skipped)", len(keep_ids), len(df))
        apply_acks(df, fetch_acks(session, keep_ids, args.workers))

        output_path = os.path.join(args.output_dir, f"operational_incident_report_revised_{label}.xlsx")
        export_to_excel(build_report(df, fix_stats), output_path)
        log.info("Done: %s", output_path)
        return 0
    except Exception as e:
        log.critical("Pipeline failed: %s", e, exc_info=True)
        return 1


if __name__ == "__main__":
    sys.exit(main())
