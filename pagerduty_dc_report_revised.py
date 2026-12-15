#!/usr/bin/env python3
"""Datacenter / alert deep-dive: every sheet from pagerduty_report_revised.py plus per-datacenter analysis.

Reuses pagerduty_report_revised.py (fetching, per-incident acknowledgements, test-incident removal, alert-name
repair, UNKNOWN-datacenter recovery from titles and alert bodies) and adds the extra sheets on top of its report.
Unlike pagerduty_dc_report.py, it does not import the original pagerduty_report.py.

Usage:
  PAGERDUTY_API_TOKEN=... python3 pagerduty_dc_report_revised.py                      # prompts for months
  PAGERDUTY_API_TOKEN=... python3 pagerduty_dc_report_revised.py --months 2026-09 2026-10 2026-11
  PAGERDUTY_API_TOKEN=... python3 pagerduty_dc_report_revised.py --months 2025-03 2026-12 --top-n 10
Any past or future months can be given; months need not be contiguous.
"""
import argparse
import logging
import os
import re
import sys

import numpy as np
import pandas as pd

import pagerduty_report_revised as pr

log = logging.getLogger("pagerduty_dc_report_revised")

MIN_COUNT_FOR_RANKING = 5  # ignore one-off alerts when ranking by MTTA/MTTR
REPEAT_HOST_MIN = 5
HOST_RE = re.compile(r"\b((?:h|os|bs)\d+-[a-zA-Z0-9]+)\b")


def analyze_unknown_noise(df: pd.DataFrame) -> dict:
    """Blip/flood detection for UNKNOWN-datacenter incidents, grouped by alert name (the DC is unavailable).
    Same thresholds as pagerduty_report; this does not change which incidents the main report removes."""
    unk = df[df["datacenter"] == pr.DEFAULT_DC].copy()
    if unk.empty:
        return {}
    unk["blip"], unk["flood"] = False, False
    for _, g in unk.groupby("alert_name"):
        times = g["created_at"].dt.tz_convert("UTC").dt.tz_localize(None).to_numpy()
        blips = pr.rows_near_triggers(times, pr.trigger_times(times, pr.BLIP_WINDOW, pr.BLIP_THRESHOLD), pr.BLIP_WINDOW)
        floods = pr.rows_near_triggers(
            times, pr.trigger_times(times, pr.FLOOD_WINDOW, pr.FLOOD_THRESHOLD + 1), pr.FLOOD_WINDOW)
        unk.loc[g.index, "blip"] = blips
        unk.loc[g.index, "flood"] = floods & (g["service_id"] != pr.FLOOD_BYPASS_SERVICE).to_numpy()
    unk["noise"] = unk["blip"] | unk["flood"]

    by_alert = unk.groupby("alert_name").agg(
        total=("incident_id", "count"), blips_overlapping=("blip", "sum"), floods_overlapping=("flood", "sum"),
        noise_removed=("noise", "sum")).reset_index()
    by_alert["valid_remaining"] = by_alert["total"] - by_alert["noise_removed"]
    by_alert["noise_pct"] = (by_alert["noise_removed"] / by_alert["total"] * 100).round(2)
    by_alert = by_alert.sort_values("total", ascending=False)

    # Known datacenter codes appearing anywhere in the title show which UNKNOWN incidents could be re-attributed.
    known = sorted(set(df["datacenter"]) - {pr.DEFAULT_DC})
    hint = unk["title"].str.extract(r"\b(" + "|".join(map(re.escape, known)) + r")\b", flags=re.IGNORECASE)[0] \
        if known else pd.Series(index=unk.index, dtype="object")
    unk["hinted_dc"] = hint.str.upper()
    hints = (unk.dropna(subset=["hinted_dc"]).groupby(["hinted_dc", "alert_name"])
             .agg(incidents=("incident_id", "count"), sample_title=("title", "first")).reset_index()
             .sort_values("incidents", ascending=False))

    n, noisy = len(unk), int(unk["noise"].sum())
    summary = pd.DataFrame([
        ("UNKNOWN-DC incidents", n),
        ("Flagged as blips (by alert name)", int(unk["blip"].sum())),
        ("Flagged as floods (by alert name)", int(unk["flood"].sum())),
        ("Noise (blips or floods, union)", noisy),
        ("Valid remaining after noise", n - noisy),
        ("Noise %", round(noisy / n * 100, 2)),
        ("Incidents whose title contains a known datacenter code", int(unk["hinted_dc"].notna().sum())),
        ("Note", "Indicative only: these are NOT removed from the main report's counts."),
    ], columns=["Metric", "Value"])
    return {"UNKNOWN Noise Summary": summary, "UNKNOWN Noise by Alert": by_alert, "UNKNOWN DC Hints": hints}


def parse_months(values: list) -> list:
    months = []
    for v in values:
        for token in re.split(r"[,\s]+", v.strip()):
            if not token:
                continue
            if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", token):
                raise ValueError(f"Invalid month '{token}', expected YYYY-MM.")
            months.append(token)
    if not months:
        raise ValueError("No months given.")
    return sorted(set(months))


def prompt_months() -> list:
    raw = input("Months to report on, YYYY-MM separated by spaces or commas (e.g. 2026-09 2026-10): ")
    return parse_months([raw])


COMPONENT_HARDWARE = {"hosts": "Compute Host", "blockstorage": "Block Storage", "objectstorage": "Object Storage"}
AUTO_RESOLVE_MIN, AUTO_RESOLVE_MAX = 1439.5, 1440.5  # PagerDuty auto-resolves after 24h; not a real fix time
LONG_RUNNING_MIN = 1441


def normalize(df: pd.DataFrame) -> tuple:
    """pagerduty_report_revised.normalize (test removal, name repair, title recovery) plus the 24h auto-resolve
    flags used by the extra sheets. Returns (frame, stats)."""
    df, stats = pr.normalize(df)
    df["auto_resolved"] = df["mttr_minutes"].between(AUTO_RESOLVE_MIN, AUTO_RESOLVE_MAX)
    df["mttr_excl_auto"] = df["mttr_minutes"].where(~df["auto_resolved"])
    return df, stats


def p90(s: pd.Series) -> float:
    return s.quantile(0.9)


def agg_metrics(frame: pd.DataFrame, by) -> pd.DataFrame:
    g = frame.groupby(by)
    out = g.agg(
        incidents=("incident_id", "count"),
        mean_mtta_min=("mtta_minutes", "mean"),
        median_mtta_min=("mtta_minutes", "median"),
        p90_mtta_min=("mtta_minutes", p90),
        mean_mttr_min=("mttr_minutes", "mean"),
        median_mttr_min=("mttr_minutes", "median"),
        p90_mttr_min=("mttr_minutes", p90),
        total_resolution_hours=("mttr_minutes", lambda s: s.sum() / 60),
        unacked=("mtta_minutes", lambda s: s.isna().sum()),
        high_urgency=("severity_urgency", lambda s: (s == "HIGH").sum()),
        auto_resolved=("auto_resolved", "sum"),
        over_24h=("mttr_minutes", lambda s: (s > LONG_RUNNING_MIN).sum()),
        median_mttr_excl_auto_min=("mttr_excl_auto", "median"),
        p90_mttr_excl_auto_min=("mttr_excl_auto", p90),
        total_hours_excl_auto=("mttr_excl_auto", lambda s: s.sum() / 60),
    ).reset_index()
    out["unacked_pct"] = out["unacked"] / out["incidents"] * 100
    out["high_urgency_pct"] = out["high_urgency"] / out["incidents"] * 100
    out["auto_resolved_pct"] = out["auto_resolved"] / out["incidents"] * 100
    return out.round(2)


def priority_ranking(clean: pd.DataFrame) -> pd.DataFrame:
    """priority_score = real (non-auto-resolved) incidents x median MTTR excluding auto-resolves / 60.
    24h auto-resolves are excluded because they reflect an ignored alert, not time spent fixing it."""
    out = agg_metrics(clean, "alert_name")
    real = out["incidents"] - out["auto_resolved"]
    out["priority_score_incl_auto"] = (out["incidents"] * out["median_mttr_min"].fillna(0) / 60).round(2)
    out["priority_score"] = (real * out["median_mttr_excl_auto_min"].fillna(0) / 60).round(2)
    share = out["incidents"] / len(clean) * 100
    out["share_of_all_incidents_pct"] = share.round(2)
    out["note"] = np.where(out["auto_resolved_pct"] >= 50, "Mostly auto-resolved at 24h: likely stale or ignored", "")
    out = out.assign(_share=share).sort_values("priority_score", ascending=False)
    out["cumulative_share_pct"] = out["_share"].cumsum().clip(upper=100).round(2)
    return out.drop(columns="_share")


def top_alerts_per_dc(clean: pd.DataFrame, top_n: int) -> pd.DataFrame:
    stats = agg_metrics(clean, ["datacenter", "alert_name"])
    stats["rank_in_dc"] = stats.groupby("datacenter")["incidents"].rank(method="first", ascending=False)
    top = stats[stats["rank_in_dc"] <= top_n].copy()
    dc_totals = clean.groupby("datacenter")["incident_id"].count()
    top["pct_of_dc_incidents"] = (top["incidents"] / top["datacenter"].map(dc_totals) * 100).round(2)
    top["rank_in_dc"] = top["rank_in_dc"].astype(int)
    return top.sort_values(["datacenter", "rank_in_dc"])


def build(df: pd.DataFrame, top_n: int, fix_stats: dict = None) -> dict:
    noise = df["is_blip"] | df["is_flood"]
    clean = df[~noise].copy()
    clean["month"] = clean["created_at"].dt.strftime("%Y-%m")
    clean["hostname"] = clean["title"].str.extract(HOST_RE)[0].str.lower()
    # Off hours = outside Mon-Fri 08:00-18:00 UTC
    hour, dow = clean["created_at"].dt.hour, clean["created_at"].dt.dayofweek
    clean["off_hours"] = (dow >= 5) | (hour < 8) | (hour >= 18)

    report = {}
    total, valid = len(df), len(clean)
    unknown = (clean["datacenter"] == pr.DEFAULT_DC).sum()
    summary = [
        ("Total incidents fetched", total),
        ("Valid incidents (blips and floods removed)", valid),
        ("Blips removed", int(df["is_blip"].sum())),
        ("Floods removed", int(df["is_flood"].sum())),
        ("Incidents with UNKNOWN datacenter", int(unknown)),
        ("UNKNOWN datacenter share %", round(unknown / valid * 100, 2) if valid else 0),
        ("Never acknowledged %", round(clean["mtta_minutes"].isna().mean() * 100, 2) if valid else 0),
        ("Off-hours incidents %", round(clean["off_hours"].mean() * 100, 2) if valid else 0),
        ("Overall median MTTA (min)", round(clean["mtta_minutes"].median(), 2)),
        ("Overall median MTTR (min)", round(clean["mttr_minutes"].median(), 2)),
        ("Overall mean MTTA (min)", pr.mean_or_zero(clean["mtta_minutes"])),
        ("Overall mean MTTR (min)", pr.mean_or_zero(clean["mttr_minutes"])),
        ("Auto-resolved at 24h (not real fix time)", int(clean["auto_resolved"].sum())),
        ("Auto-resolved %", round(clean["auto_resolved"].mean() * 100, 2) if valid else 0),
        ("Overall median MTTR excl. auto-resolved (min)", round(clean["mttr_excl_auto"].median(), 2)),
        ("Incidents re-attributed from UNKNOWN using title datacenter code",
         int((clean["datacenter_source"] == "title").sum())),
        ("Incidents re-attributed from UNKNOWN using datacenter code in alert body",
         int((clean["datacenter_source"] == "alert_body").sum())),
    ]
    fix_stats = fix_stats or {}
    body = fix_stats.get("body", {})
    summary += [
        ("Alert-body lookups with several different datacenter codes (left UNKNOWN)", body.get("ambiguous", 0)),
        ("Test incidents removed", fix_stats.get("test", 0)),
        ("Alert names repaired (site tags, FIRING:n, ticket IDs, Border Router sites)", fix_stats.get("renamed", 0)),
    ]
    report["DC Report Summary"] = pd.DataFrame(summary, columns=["Metric", "Value"])

    report["DC x Month"] = clean.pivot_table(
        index="datacenter", columns="month", values="incident_id", aggfunc="count",
        fill_value=0, margins=True, margins_name="Total").reset_index().sort_values("Total", ascending=False)
    report["DC x Hardware"] = clean.pivot_table(
        index="datacenter", columns="hardware_type", values="incident_id", aggfunc="count",
        fill_value=0, margins=True, margins_name="Total Incidents").reset_index()
    report["DC x Month x Hardware"] = clean.pivot_table(
        index=["month", "datacenter"], columns="hardware_type", values="incident_id", aggfunc="count",
        fill_value=0, margins=True, margins_name="Total").reset_index()
    report["DC Response Metrics"] = agg_metrics(clean, "datacenter").sort_values("incidents", ascending=False)
    report["DC Month Response Metrics"] = agg_metrics(clean, ["month", "datacenter"])

    report["Top Alerts per DC"] = top_alerts_per_dc(clean, top_n)
    report["Top Alerts per DC per Month"] = (
        agg_metrics(clean, ["month", "datacenter", "alert_name"])
        .assign(rank=lambda d: d.groupby(["month", "datacenter"])["incidents"].rank(method="first", ascending=False))
        .query("rank <= @top_n").astype({"rank": int}).sort_values(["month", "datacenter", "rank"]))

    ranking = priority_ranking(clean)
    report["Fix First (Priority)"] = ranking
    report["Fix First by Total Hours"] = ranking.sort_values("total_hours_excl_auto", ascending=False).head(50)
    report["Highest Volume Alerts"] = ranking.sort_values("incidents", ascending=False).head(50)
    report["Auto-Resolved Alerts"] = (ranking[ranking["auto_resolved"] > 0]
                                      .sort_values("auto_resolved", ascending=False)
                                      [["alert_name", "incidents", "auto_resolved", "auto_resolved_pct",
                                        "unacked_pct", "high_urgency_pct", "note"]])
    eligible = ranking[ranking["incidents"] >= MIN_COUNT_FOR_RANKING]
    report["Longest MTTA Alerts"] = eligible.sort_values("median_mtta_min", ascending=False).head(50)
    report["Longest MTTR Alerts"] = eligible.sort_values(
        "median_mttr_excl_auto_min", ascending=False, na_position="last").head(50)
    report["Longest MTTA by DC"] = (agg_metrics(clean, ["datacenter", "alert_name"])
                                    .query("incidents >= @MIN_COUNT_FOR_RANKING")
                                    .sort_values("median_mtta_min", ascending=False).head(100))
    report["Longest MTTR by DC"] = (agg_metrics(clean, ["datacenter", "alert_name"])
                                    .query("incidents >= @MIN_COUNT_FOR_RANKING")
                                    .sort_values("median_mttr_excl_auto_min", ascending=False,
                                                 na_position="last").head(100))

    trend = clean.pivot_table(index="alert_name", columns="month", values="incident_id",
                              aggfunc="count", fill_value=0)
    months = sorted(trend.columns)
    if len(months) >= 2:
        trend["change_first_to_last"] = trend[months[-1]] - trend[months[0]]
    trend["Total"] = trend[months].sum(axis=1)
    report["Alert Trend by Month"] = trend.sort_values("Total", ascending=False).reset_index()

    report["Alert x Urgency"] = clean.pivot_table(
        index="alert_name", columns="severity_urgency", values="incident_id", aggfunc="count",
        fill_value=0, margins=True, margins_name="Total").reset_index().sort_values("Total", ascending=False)

    hosts = clean.dropna(subset=["hostname"]).groupby(["datacenter", "hostname"]).agg(
        incidents=("incident_id", "count"), distinct_alerts=("alert_name", "nunique"),
        top_alert=("alert_name", lambda s: s.value_counts().index[0]),
        mean_mttr_min=("mttr_minutes", "mean")).reset_index()
    report["Repeat Offender Hosts"] = (hosts[hosts["incidents"] >= REPEAT_HOST_MIN]
                                       .sort_values("incidents", ascending=False).round(2))

    # The datacenter could not be parsed from these titles, so they hide real per-DC load.
    unk = clean[clean["datacenter"] == pr.DEFAULT_DC]
    report["UNKNOWN DC Alerts"] = agg_metrics(unk, "alert_name").sort_values("incidents", ascending=False) \
        if len(unk) else pd.DataFrame()
    report["UNKNOWN DC Sample Titles"] = (unk.groupby("alert_name")["title"].first().reset_index()
                                          .head(200) if len(unk) else pd.DataFrame())

    report.update(analyze_unknown_noise(df))

    report["Off-Hours by DC"] = (clean.groupby("datacenter")["off_hours"].agg(["sum", "mean"])
                                 .rename(columns={"sum": "off_hours_incidents", "mean": "off_hours_pct"})
                                 .assign(off_hours_pct=lambda d: (d["off_hours_pct"] * 100).round(2))
                                 .reset_index().sort_values("off_hours_incidents", ascending=False))
    # Blips and floods overlap (a flood is also a blip), so only noise_removed (the union) is additive.
    noise_by_dc = df.assign(is_noise=noise).groupby("datacenter").agg(
        total=("incident_id", "count"),
        blips_overlapping=("is_blip", "sum"),
        floods_overlapping=("is_flood", "sum"),
        both_blip_and_flood=("is_blip", lambda s: int((s & df.loc[s.index, "is_flood"]).sum())),
        noise_removed=("is_noise", "sum"),
    ).reset_index()
    noise_by_dc["valid_remaining"] = noise_by_dc["total"] - noise_by_dc["noise_removed"]
    noise_by_dc["noise_pct"] = (noise_by_dc["noise_removed"] / noise_by_dc["total"] * 100).round(2)
    report["Noise by DC"] = noise_by_dc.sort_values("total", ascending=False)
    report["Raw Cleansed Data"] = clean.drop(columns=["is_blip", "is_flood"])
    return report


def merge_reports(base: dict, extra: dict) -> dict:
    """Old report sheets plus the new ones; the extended raw data replaces the original raw sheet."""
    raw_sheets = ["Raw Cleansed Data", "Isolated Blip Incidents", "Isolated Alert Floods"]
    merged = {"Executive Summary": base["Executive Summary"]}
    merged.update({k: v for k, v in extra.items() if k not in raw_sheets})
    for k, v in base.items():
        if k not in raw_sheets:
            merged.setdefault(k, v)
    for k in raw_sheets:
        merged[k] = extra.get(k, base.get(k))
    return merged


def parse_args():
    p = argparse.ArgumentParser(description="Per-datacenter PagerDuty alert analysis.")
    p.add_argument("--months", nargs="+", metavar="YYYY-MM", help="Months to include (prompted if omitted)")
    p.add_argument("--top-n", type=int, default=10, help="Top alerts kept per datacenter")
    p.add_argument("--output-dir", default=".")
    p.add_argument("--workers", type=int, default=pr.DEFAULT_WORKERS)
    p.add_argument("--chunk-days", type=int, default=pr.DEFAULT_CHUNK_DAYS)
    p.add_argument("--no-body-recovery", action="store_true",
                   help="Skip reading alert bodies to recover UNKNOWN datacenters (saves one API call per UNKNOWN incident)")
    return p.parse_args()


def main() -> int:
    token = os.getenv("PAGERDUTY_API_TOKEN")
    if not token:
        log.critical("PAGERDUTY_API_TOKEN environment variable is not set.")
        return 1
    args = parse_args()
    try:
        months = parse_months(args.months) if args.months else prompt_months()
        label = f"{months[0]}_to_{months[-1]}".replace("-", "") if len(months) > 1 else months[0].replace("-", "")
        session = pr.build_session(token, args.workers)
        incidents, seen = [], set()
        for m in months:
            start, end, _ = pr.month_range(int(m[:4]), int(m[5:7]))
            log.info("Fetching %s (%s to %s)", m, start, end)
            for inc in pr.fetch_incidents(session, start, end, pr.TARGET_SERVICE_IDS, args.chunk_days, args.workers):
                if inc["id"] not in seen:
                    seen.add(inc["id"])
                    incidents.append(inc)
        if not incidents:
            log.info("No incidents found.")
            return 0
        log.info("Fetched %d incidents", len(incidents))

        df, fix_stats = normalize(pr.parse_incidents(incidents))
        log.info("Fixes: %d test incidents removed, %d alert names repaired, %d re-attributed from UNKNOWN",
                 fix_stats["test"], fix_stats["renamed"], fix_stats["recovered"])
        df = pr.flag_noise(df)
        if not args.no_body_recovery:
            # Only non-noise UNKNOWN incidents are checked, after noise flagging, which skips UNKNOWN anyway.
            ids = df.loc[(df["datacenter"] == pr.DEFAULT_DC) & ~(df["is_blip"] | df["is_flood"]), "incident_id"].tolist()
            log.info("Reading alert bodies of %d UNKNOWN-datacenter incidents", len(ids))
            body_stats = pr.recover_datacenters_from_bodies(df, pr.fetch_alert_texts(session, ids, args.workers))
            fix_stats["body"] = body_stats
            log.info("Alert bodies: %d recovered, %d ambiguous (left UNKNOWN), %d without alerts",
                     body_stats["recovered"], body_stats["ambiguous"], body_stats["no_alert"])
        # Acks are only needed for incidents that survive noise filtering; blip/flood rows keep blank MTTA.
        keep_ids = df.loc[~(df["is_blip"] | df["is_flood"]), "incident_id"].tolist()
        log.info("Fetching acknowledgements for %d of %d incidents (noise skipped)", len(keep_ids), len(df))
        pr.apply_acks(df, pr.fetch_acks(session, keep_ids, args.workers))
        out = os.path.join(args.output_dir, f"datacenter_alert_report_revised_{label}.xlsx")
        pr.export_to_excel(merge_reports(pr.build_report(df, fix_stats), build(df, args.top_n, fix_stats)), out)
        log.info("Done: %s", out)
        return 0
    except Exception as e:
        log.critical("Pipeline failed: %s", e, exc_info=True)
        return 1


if __name__ == "__main__":
    sys.exit(main())
