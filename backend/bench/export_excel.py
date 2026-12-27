"""Reusable Excel comparison report generator for Terminator v2.

Usage:
    python -m backend.bench.export_excel
    python -m backend.bench.export_excel --include-supabase
    python -m backend.bench.export_excel --records-path bench/records.jsonl --out bench/ADK_vs_AgentFramework_Comparison.xlsx

Keeps Replay and Live modes strictly separated on separate sheets and uses dynamic
Excel formulas throughout. Never writes secrets, cookies, or API keys.
"""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from backend.bench.record import (
    DEFAULT_RECORDS_PATH,
    BenchRecord,
    count_wasted_calls,
    load_records,
)

DEFAULT_OUT_PATH = Path("bench/ADK_vs_AgentFramework_Comparison.xlsx")

# Palette — clean executive navy / slate theme
NAVY = "0F172A"
SLATE_HDR = "1E293B"
SUB_HDR = "334155"
ACCENT_BLUE = "2563EB"
ACCENT_TEAL = "0D9488"
ACCENT_INDIGO = "4F46E5"
LIGHT_BG = "F8FAFC"
ZEBRA = "F1F5F9"
WHITE = "FFFFFF"
BORDER_COLOR = "CBD5E1"
GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
RED_BG = "FEE2E2"
RED_FG = "991B1B"
AMBER_BG = "FEF3C7"
AMBER_FG = "92400E"
BLUE_BG = "DBEAFE"
BLUE_FG = "1E40AF"
MUTED_FG = "475569"

_THIN = Side(style="thin", color=BORDER_COLOR)
_MED_NAVY = Side(style="medium", color=NAVY)
BORDER_CELL = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
BORDER_HDR = Border(left=_THIN, right=_THIN, top=_MED_NAVY, bottom=_MED_NAVY)

FONT_TITLE = Font(name="Calibri", size=17, bold=True, color=WHITE)
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="CBD5E1")
FONT_SEC = Font(name="Calibri", size=12, bold=True, color=NAVY)
FONT_HDR = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_CELL = Font(name="Calibri", size=10, color="0F172A")
FONT_CELL_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
FONT_NOTE = Font(name="Calibri", size=9.5, italic=True, color=MUTED_FG)

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=SLATE_HDR)
FILL_SUB = PatternFill("solid", fgColor=SUB_HDR)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA)
FILL_LIGHT = PatternFill("solid", fgColor=LIGHT_BG)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)
FILL_GREEN = PatternFill("solid", fgColor=GREEN_BG)
FILL_RED = PatternFill("solid", fgColor=RED_BG)
FILL_AMBER = PatternFill("solid", fgColor=AMBER_BG)
FILL_BLUE = PatternFill("solid", fgColor=BLUE_BG)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center", wrap_text=True)


def _set_widths(ws: Any, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def _add_banner(ws: Any, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 33
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY


def _style_status(cell: Any, val: str) -> None:
    v = str(val or "").lower()
    if v in ("success", "completed", "removed"):
        cell.fill = FILL_GREEN
        cell.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
    elif v in ("failed", "timeout", "wrong_item", "tool_error_unrecovered", "gave_up", "still_visible"):
        cell.fill = FILL_RED
        cell.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)
    elif v in ("unknown", "unverified", "partial", "429_rate_limit", "true"):
        cell.fill = FILL_AMBER
        cell.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)


def fetch_live_runs_readonly() -> list[dict[str, Any]]:
    """Read non-secret run stats from Supabase (returns [] if not configured)."""
    from dotenv import load_dotenv

    from backend.db.repository import create_repository_from_env

    load_dotenv(Path(".env"), override=False)
    repo = create_repository_from_env()
    if repo.backend_name != "supabase":
        return []

    rows: list[dict[str, Any]] = []
    for r in repo.list_runs(limit=200):
        steps = repo.list_steps(r.id)
        approvals = repo.list_approvals(r.id)
        results = repo.list_results(r.id)
        errs = sum(1 for s in steps if s.outcome == "error")
        tool_counts = Counter(s.tool for s in steps)
        repeated = sum(
            1
            for i in range(1, len(steps))
            if steps[i].tool == steps[i - 1].tool and steps[i].ref_or_url == steps[i - 1].ref_or_url
        )
        wall_ms = r.totals.get("wall_ms")
        if wall_ms is None and r.started_at and r.finished_at:
            wall_ms = int((r.finished_at - r.started_at).total_seconds() * 1000)
        rows.append(
            {
                "run_id": r.id,
                "framework": r.framework,
                "model_version": r.model_version,
                "platform": r.platform,
                "status": r.status,
                "started_at": r.started_at.isoformat() if r.started_at else None,
                "finished_at": r.finished_at.isoformat() if r.finished_at else None,
                "step_budget": r.step_budget,
                "steps": len(steps),
                "tool_errors": errs,
                "repeated_calls": repeated,
                "goto_calls": tool_counts.get("goto", 0),
                "observe_calls": tool_counts.get("observe", 0),
                "wait_calls": tool_counts.get("wait", 0) + tool_counts.get("wait_for", 0),
                "click_calls": tool_counts.get("click", 0),
                "request_removal_calls": tool_counts.get("request_removal", 0),
                "approvals_total": len(approvals),
                "approvals_approved": sum(1 for a in approvals if a.decision == "approved"),
                "approvals_rejected": sum(1 for a in approvals if a.decision == "rejected"),
                "results_total": len(results),
                "verdicts": [res.verdict for res in results],
                "tokens_in": r.totals.get("tokens_in"),
                "tokens_out": r.totals.get("tokens_out"),
                "tokens_partial": bool(r.totals.get("tokens_partial", False)),
                "resume_count": int(r.totals.get("resume_count") or (1 if r.step_budget > 40 else 0)),
                "human_approval_wait_ms": r.totals.get("human_approval_wait_ms"),
                "agent_wall_ms": r.totals.get("agent_wall_ms"),
                "tool_latency_ms": r.totals.get("latency_ms", sum(s.latency_ms for s in steps)),
                "wall_ms": wall_ms,
                "error_kind": (
                    "429_rate_limit"
                    if (r.error_message and "429" in r.error_message)
                    else ("stopped" if r.status == "stopped" else ("none" if not r.error_message else "other"))
                ),
                "objective": r.objective[:100],
            }
        )
    return rows


def _find_matched_pairs(live_runs: list[dict[str, Any]]) -> list[tuple[str, dict[str, Any], dict[str, Any]]]:
    """Automatically pair completed ADK and Agent Framework runs sharing the same objective."""
    by_obj: dict[str, dict[str, list[dict[str, Any]]]] = defaultdict(lambda: defaultdict(list))
    for r in live_runs:
        if r["framework"] in ("adk", "agent_framework") and r["status"] == "completed" and r["steps"] > 0:
            key = " ".join(r["objective"].lower().split())
            by_obj[key][r["framework"]].append(r)

    pairs: list[tuple[str, dict[str, Any], dict[str, Any]]] = []
    for _key, arms in by_obj.items():
        if arms.get("adk") and arms.get("agent_framework"):
            # Pick the most recent clean run from each arm (fewest resumes, then newest).
            adk_best = sorted(arms["adk"], key=lambda x: (x["resume_count"], x["started_at"] or ""))[0]
            af_best = sorted(arms["agent_framework"], key=lambda x: (x["resume_count"], x["started_at"] or ""))[0]
            pairs.append((adk_best["objective"], adk_best, af_best))
    # Cleanest (single-pass) pairs first.
    pairs.sort(key=lambda t: (t[1]["resume_count"] + t[2]["resume_count"], t[1]["steps"]))
    return pairs


def build_comparison_workbook(
    replay_records: list[BenchRecord],
    live_runs: list[dict[str, Any]] | None = None,
    *,
    out_path: Path = DEFAULT_OUT_PATH,
) -> Path:
    live = live_runs or []
    wb = Workbook()

    ws_exec = wb.active
    ws_exec.title = "Executive Summary"
    ws_arch = wb.create_sheet("Architecture & Runtime")
    ws_cases = wb.create_sheet("Replay Case Matrix")
    ws_pairs = wb.create_sheet("Matched Live Pairs")
    ws_live = wb.create_sheet("Live Runs Log")
    ws_raw = wb.create_sheet("Replay Raw Data")

    for ws in (ws_exec, ws_arch, ws_cases, ws_pairs, ws_live, ws_raw):
        ws.sheet_view.showGridLines = ws in (ws_live, ws_raw)

    # -------------------------------------------------------------------------
    # SHEET 6: Replay Raw Data
    # -------------------------------------------------------------------------
    raw_headers = [
        "Run ID", "Mode", "Framework", "Model ID", "Temp", "Case ID", "Repeat",
        "Failure Mode", "Success (1/0)", "Steps", "Wasted Calls",
        "goto", "observe", "wait", "click", "request_removal",
        "Zero-Call Flag", "Model Calls", "Tokens In", "Tokens Out",
        "Wall ms", "Cold Start ms", "Verdicts", "SDK Response ID", "SDK Session ID",
    ]
    _add_banner(
        ws_raw,
        len(raw_headers),
        "Replay Raw Data — bench/records.jsonl",
        f"{len(replay_records)} sequential replay benchmark rows. Dynamic formulas on Summary & Case Matrix read directly from this sheet.",
    )
    ws_raw.row_dimensions[3].height = 26
    for c_idx, h in enumerate(raw_headers, start=1):
        c = ws_raw.cell(3, c_idx, h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = ALIGN_C
        c.border = BORDER_HDR

    raw_start = 4
    zero_call_llm_count = 0
    for i, r in enumerate(replay_records):
        rr = raw_start + i
        fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
        tc_counts = Counter(tc.name for tc in r.tool_calls)
        zero_flag = "YES" if (r.framework != "baseline" and len(r.tool_calls) == 0) else ""
        if zero_flag:
            zero_call_llm_count += 1
        vals = [
            r.run_id[:8], r.mode, r.framework, r.model_id, r.temperature, r.case_id, r.repeat,
            r.failure_mode, f'=IF(H{rr}="success",1,0)', len(r.tool_calls), count_wasted_calls(r.tool_calls),
            tc_counts.get("goto", 0), tc_counts.get("observe", 0),
            tc_counts.get("wait", 0) + tc_counts.get("wait_for", 0),
            tc_counts.get("click", 0), tc_counts.get("request_removal", 0),
            zero_flag,
            r.model_calls if r.model_calls is not None else "",
            r.tokens_in if r.tokens_in is not None else "",
            r.tokens_out if r.tokens_out is not None else "",
            r.wall_ms, r.cold_start_ms if r.cold_start_ms is not None else "",
            ", ".join(v.verdict for v in r.verdicts) or "—",
            r.sdk_response_id or "", r.sdk_session_id or "",
        ]
        ws_raw.row_dimensions[rr].height = 19
        for c_idx, v in enumerate(vals, start=1):
            c = ws_raw.cell(rr, c_idx, v)
            c.font = FONT_CELL
            c.fill = fill
            c.border = BORDER_CELL
            if c_idx in (5, 7, 9, 10, 11, 12, 13, 14, 15, 16, 18, 19, 20, 21, 22):
                c.alignment = ALIGN_R
                c.number_format = "0.0" if c_idx == 5 else "#,##0"
            elif c_idx in (2, 3, 6, 8, 17, 23):
                c.alignment = ALIGN_C
            else:
                c.alignment = ALIGN_L
        _style_status(ws_raw.cell(rr, 8), r.failure_mode)
        if zero_flag:
            ws_raw.cell(rr, 17).fill = FILL_AMBER
            ws_raw.cell(rr, 17).font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)

    raw_end = max(raw_start, raw_start + len(replay_records) - 1)
    ws_raw.freeze_panes = "A4"
    ws_raw.auto_filter.ref = f"A3:{get_column_letter(len(raw_headers))}{raw_end}"
    _set_widths(
        ws_raw,
        {
            1: 11, 2: 9, 3: 17, 4: 24, 5: 7, 6: 24, 7: 8, 8: 22, 9: 11, 10: 8, 11: 12,
            12: 7, 13: 9, 14: 7, 15: 7, 16: 15, 17: 13, 18: 11, 19: 11, 20: 11,
            21: 10, 22: 13, 23: 16, 24: 18, 25: 18,
        },
    )

    # -------------------------------------------------------------------------
    # SHEET 5: Live Runs Log
    # -------------------------------------------------------------------------
    live_headers = [
        "Run ID", "Framework", "Model", "Platform", "Status", "Steps", "Step Budget",
        "Resumes", "Tool Errors", "Repeated", "goto", "observe", "wait", "click",
        "request_removal", "Approvals", "Verdicts", "Tokens In", "Tokens Out",
        "Tokens Partial", "Human Wait ms", "Agent Wall ms", "Tool Lat ms", "Error Kind", "Objective",
    ]
    _add_banner(
        ws_live,
        len(live_headers),
        "Live Runs Log — Supabase Export (Decision Metrics)",
        f"{len(live)} recorded live runs. Latency includes live network/site load; Agent Wall ms subtracts human approval wait time when recorded.",
    )
    ws_live.row_dimensions[3].height = 26
    for c_idx, h in enumerate(live_headers, start=1):
        c = ws_live.cell(3, c_idx, h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = ALIGN_C
        c.border = BORDER_HDR

    live_start = 4
    for i, r in enumerate(live):
        rr = live_start + i
        fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
        vals = [
            r["run_id"][:8], r["framework"], r["model_version"], r["platform"] or "—", r["status"],
            r["steps"], r["step_budget"], r["resume_count"], r["tool_errors"], r["repeated_calls"],
            r["goto_calls"], r["observe_calls"], r["wait_calls"], r["click_calls"],
            r["request_removal_calls"], r["approvals_total"],
            ", ".join(r["verdicts"]) if r["verdicts"] else "—",
            r["tokens_in"] if r["tokens_in"] is not None else "",
            r["tokens_out"] if r["tokens_out"] is not None else "",
            "partial" if r["tokens_partial"] else "",
            r["human_approval_wait_ms"] if r["human_approval_wait_ms"] is not None else "",
            r["agent_wall_ms"] if r["agent_wall_ms"] is not None else "",
            r["tool_latency_ms"] if r["tool_latency_ms"] is not None else "",
            r["error_kind"], r["objective"],
        ]
        ws_live.row_dimensions[rr].height = 20
        for c_idx, v in enumerate(vals, start=1):
            c = ws_live.cell(rr, c_idx, v)
            c.font = FONT_CELL
            c.fill = fill
            c.border = BORDER_CELL
            if c_idx in (6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 18, 19, 21, 22, 23):
                c.alignment = ALIGN_R
                c.number_format = "#,##0"
            elif c_idx in (1, 2, 4, 5, 17, 20, 24):
                c.alignment = ALIGN_C
            else:
                c.alignment = ALIGN_L
        _style_status(ws_live.cell(rr, 5), r["status"])
        if r["tokens_partial"]:
            _style_status(ws_live.cell(rr, 20), "partial")
        if r["error_kind"] == "429_rate_limit":
            _style_status(ws_live.cell(rr, 24), "429_rate_limit")

    live_end = max(live_start, live_start + len(live) - 1)
    if live:
        sr = live_end + 2
        ws_live.cell(sr, 1, "Live Summary by Framework (formula-driven)").font = FONT_SEC
        sh = sr + 1
        s_hdrs = ["Framework", "Total Runs", "Completed", "Failed", "Completion %", "Total Steps", "Tool Errors", "wait calls", "429 Limits", "Tokens In", "Tokens Out"]
        ws_live.row_dimensions[sh].height = 24
        for c_idx, h in enumerate(s_hdrs, start=1):
            c = ws_live.cell(sh, c_idx, h)
            c.font = FONT_HDR
            c.fill = FILL_SUB
            c.alignment = ALIGN_C
            c.border = BORDER_HDR
        for i, fw in enumerate(("adk", "agent_framework")):
            rr = sh + 1 + i
            ws_live.row_dimensions[rr].height = 20
            fvals = [
                fw,
                f'=COUNTIF($B${live_start}:$B${live_end},A{rr})',
                f'=COUNTIFS($B${live_start}:$B${live_end},A{rr},$E${live_start}:$E${live_end},"completed")',
                f'=COUNTIFS($B${live_start}:$B${live_end},A{rr},$E${live_start}:$E${live_end},"failed")',
                f'=IFERROR(C{rr}/B{rr},0)',
                f'=SUMIF($B${live_start}:$B${live_end},A{rr},$F${live_start}:$F${live_end})',
                f'=SUMIF($B${live_start}:$B${live_end},A{rr},$I${live_start}:$I${live_end})',
                f'=SUMIF($B${live_start}:$B${live_end},A{rr},$M${live_start}:$M${live_end})',
                f'=COUNTIFS($B${live_start}:$B${live_end},A{rr},$X${live_start}:$X${live_end},"429_rate_limit")',
                f'=SUMIF($B${live_start}:$B${live_end},A{rr},$R${live_start}:$R${live_end})',
                f'=SUMIF($B${live_start}:$B${live_end},A{rr},$S${live_start}:$S${live_end})',
            ]
            for c_idx, v in enumerate(fvals, start=1):
                c = ws_live.cell(rr, c_idx, v)
                c.font = FONT_CELL_BOLD if c_idx == 1 else FONT_CELL
                c.fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
                c.border = BORDER_CELL
                c.alignment = ALIGN_C if c_idx == 1 else ALIGN_R
                c.number_format = "0.0%" if c_idx == 5 else ("#,##0" if c_idx > 1 else "@")

    ws_live.freeze_panes = "A4"
    ws_live.auto_filter.ref = f"A3:{get_column_letter(len(live_headers))}{live_end}"
    _set_widths(
        ws_live,
        {
            1: 11, 2: 17, 3: 22, 4: 11, 5: 13, 6: 8, 7: 11, 8: 9, 9: 11, 10: 10,
            11: 7, 12: 9, 13: 7, 14: 7, 15: 15, 16: 10, 17: 20, 18: 12, 19: 12,
            20: 13, 21: 13, 22: 13, 23: 11, 24: 15, 25: 44,
        },
    )

    # -------------------------------------------------------------------------
    # SHEET 4: Matched Live Pairs (auto-matched by objective)
    # -------------------------------------------------------------------------
    _add_banner(
        ws_pairs,
        9,
        "Matched Live Head-to-Head Pairs",
        "Auto-matched completed ADK vs Agent Framework runs sharing the same objective. Decision metrics only (n=1 per pair).",
    )
    pairs = _find_matched_pairs(live)
    pair_links: list[dict[str, Any]] = []
    cur = 4
    if not pairs:
        ws_pairs.cell(4, 1, "No matched completed ADK/Agent Framework live pairs found. Run with --include-supabase after running identical objectives on both arms.").font = FONT_NOTE
    else:
        for p_idx, (obj_text, adk_r, af_r) in enumerate(pairs, start=1):
            is_continued = adk_r["resume_count"] > 0 or af_r["resume_count"] > 0
            ws_pairs.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=9)
            ws_pairs.cell(
                cur, 1,
                f"Pair {p_idx} — {'Single-pass comparison' if not is_continued else 'Continued multi-segment run'}",
            ).font = FONT_SEC
            ws_pairs.row_dimensions[cur].height = 22
            cur += 1
            ws_pairs.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=9)
            ws_pairs.cell(cur, 1, f'Objective: "{obj_text}"').font = FONT_NOTE
            ws_pairs.row_dimensions[cur].height = 18
            cur += 1
            ws_pairs.merge_cells(start_row=cur, start_column=5, end_row=cur, end_column=9)
            ws_pairs.row_dimensions[cur].height = 23
            for col_i, h in enumerate(["Metric", "Google ADK", "Agent Framework", "Delta (AF - ADK)", "Note"], start=1):
                c = ws_pairs.cell(cur, col_i, h)
                c.font = FONT_HDR
                c.fill = FILL_HDR
                c.alignment = ALIGN_C
                c.border = BORDER_HDR
            for col_i in range(6, 10):
                ws_pairs.cell(cur, col_i).fill = FILL_HDR
                ws_pairs.cell(cur, col_i).border = BORDER_HDR
            cur += 1

            step_row = cur + 2
            err_row = cur + 4
            tok_row = cur + 8
            metrics = [
                ("Run ID (short)", adk_r["run_id"][:8], af_r["run_id"][:8], "—", "From Supabase runs table", None),
                ("Status", adk_r["status"], af_r["status"], "—", "Both reached completed", None),
                ("Steps (total)", adk_r["steps"], af_r["steps"], "diff", "Lower = fewer tool calls", "#,##0"),
                ("Resume Count", adk_r["resume_count"], af_r["resume_count"], "diff", "0 = clean single pass", "#,##0"),
                ("Tool Errors", adk_r["tool_errors"], af_r["tool_errors"], "diff", "Gate/tool errors recorded", "#,##0"),
                ("goto / observe / wait", f"{adk_r['goto_calls']} / {adk_r['observe_calls']} / {adk_r['wait_calls']}", f"{af_r['goto_calls']} / {af_r['observe_calls']} / {af_r['wait_calls']}", "—", "Exposes extra waits & reloads", None),
                ("click / request_removal", f"{adk_r['click_calls']} / {adk_r['request_removal_calls']}", f"{af_r['click_calls']} / {af_r['request_removal_calls']}", "—", "Action & gate calls", None),
                ("Approvals Approved", adk_r["approvals_approved"], af_r["approvals_approved"], "diff", "User approvals granted", "#,##0"),
                ("Tokens In", adk_r["tokens_in"] if adk_r["tokens_in"] is not None else "", af_r["tokens_in"] if af_r["tokens_in"] is not None else "", "diff", "Cumulative on new runs; older continued runs = final seg. only", "#,##0"),
                ("Tokens Out", adk_r["tokens_out"] if adk_r["tokens_out"] is not None else "", af_r["tokens_out"] if af_r["tokens_out"] is not None else "", "diff", "Same note as Tokens In", "#,##0"),
                ("Verdicts", ", ".join(adk_r["verdicts"]) or "—", ", ".join(af_r["verdicts"]) or "—", "—", "Post-loop verifier outcome", None),
            ]
            for m_i, (label, v_adk, v_af, kind, m_note, num_fmt) in enumerate(metrics):
                fill = FILL_ZEBRA if m_i % 2 == 1 else FILL_WHITE
                ws_pairs.row_dimensions[cur].height = 20
                ws_pairs.merge_cells(start_row=cur, start_column=5, end_row=cur, end_column=9)
                c_lbl = ws_pairs.cell(cur, 1, label)
                c_adk = ws_pairs.cell(cur, 2, v_adk)
                c_af = ws_pairs.cell(cur, 3, v_af)
                c_del = ws_pairs.cell(cur, 4, f"=C{cur}-B{cur}" if (kind == "diff" and isinstance(v_adk, int) and isinstance(v_af, int)) else "—")
                c_nt = ws_pairs.cell(cur, 5, m_note)
                for c in (c_lbl, c_adk, c_af, c_del, c_nt):
                    c.fill = fill
                    c.border = BORDER_CELL
                for col_i in range(6, 10):
                    ws_pairs.cell(cur, col_i).fill = fill
                    ws_pairs.cell(cur, col_i).border = BORDER_CELL
                c_lbl.font = FONT_CELL_BOLD
                c_lbl.alignment = ALIGN_L
                c_adk.font = FONT_CELL
                c_af.font = FONT_CELL
                c_del.font = FONT_CELL_BOLD
                c_nt.font = FONT_NOTE
                c_nt.alignment = ALIGN_L
                if num_fmt:
                    c_adk.alignment = ALIGN_R
                    c_af.alignment = ALIGN_R
                    c_del.alignment = ALIGN_R
                    c_adk.number_format = num_fmt
                    c_af.number_format = num_fmt
                    c_del.number_format = "+#,##0;-#,##0;0"
                else:
                    c_adk.alignment = ALIGN_C
                    c_af.alignment = ALIGN_C
                    c_del.alignment = ALIGN_C
                if label == "Status":
                    _style_status(c_adk, v_adk)
                    _style_status(c_af, v_af)
                cur += 1

            note_text = (
                "CAVEAT: Historical continued run (created before cumulative token tracking) — token totals reflect the FINAL continuation segment only! Compare steps/tool mix instead."
                if (is_continued and (adk_r["tokens_partial"] or af_r["tokens_partial"] or adk_r["human_approval_wait_ms"] is None))
                else ("Clean single-pass comparison — zero continues on either arm." if not is_continued else "Cumulative totals recorded across all segments.")
            )
            note_fill = FILL_AMBER if "CAVEAT" in note_text else FILL_LIGHT
            ws_pairs.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=9)
            nc = ws_pairs.cell(cur, 1, note_text)
            nc.font = Font(name="Calibri", size=9.5, italic=True, color=AMBER_FG if "CAVEAT" in note_text else MUTED_FG)
            nc.fill = note_fill
            nc.border = BORDER_CELL
            nc.alignment = ALIGN_L
            ws_pairs.row_dimensions[cur].height = 28 if "CAVEAT" in note_text else 20
            for col_i in range(2, 10):
                ws_pairs.cell(cur, col_i).fill = note_fill
                ws_pairs.cell(cur, col_i).border = BORDER_CELL
            pair_links.append(
                {
                    "label": f"Pair {p_idx}",
                    "obj": obj_text[:38],
                    "step_row": step_row,
                    "err_row": err_row,
                    "tok_row": tok_row,
                    "caveat": "Continued (legacy final-seg tokens)" if "CAVEAT" in note_text else ("Clean single-pass" if not is_continued else "Cumulative multi-segment"),
                }
            )
            cur += 2

        # Chart of steps across matched pairs
        ch_tbl = cur
        ws_pairs.cell(ch_tbl, 1, "Matched Pair").font = FONT_HDR
        ws_pairs.cell(ch_tbl, 2, "Google ADK").font = FONT_HDR
        ws_pairs.cell(ch_tbl, 3, "Agent Framework").font = FONT_HDR
        for col_i in range(1, 4):
            ws_pairs.cell(ch_tbl, col_i).fill = FILL_SUB
            ws_pairs.cell(ch_tbl, col_i).border = BORDER_HDR
            ws_pairs.cell(ch_tbl, col_i).alignment = ALIGN_C
        for idx, pl in enumerate(pair_links, start=1):
            rr = ch_tbl + idx
            ws_pairs.cell(rr, 1, pl["label"]).border = BORDER_CELL
            ws_pairs.cell(rr, 2, f"=B{pl['step_row']}").border = BORDER_CELL
            ws_pairs.cell(rr, 3, f"=C{pl['step_row']}").border = BORDER_CELL
        bar = BarChart()
        bar.type = "col"
        bar.grouping = "clustered"
        bar.title = "Steps Taken on Matched Live Runs (Lower = More Concise)"
        bar.y_axis.title = "Steps"
        bar.style = 10
        bar.add_data(Reference(ws_pairs, min_col=2, max_col=3, min_row=ch_tbl, max_row=ch_tbl + len(pair_links)), titles_from_data=True)
        bar.set_categories(Reference(ws_pairs, min_col=1, min_row=ch_tbl + 1, max_row=ch_tbl + len(pair_links)))
        bar.series[0].graphicalProperties.solidFill = ACCENT_BLUE
        bar.series[1].graphicalProperties.solidFill = ACCENT_INDIGO
        bar.dataLabels = DataLabelList()
        bar.dataLabels.showVal = True
        bar.width = 16
        bar.height = 8.5
        ws_pairs.add_chart(bar, f"E{ch_tbl}")

    _set_widths(ws_pairs, {1: 24, 2: 18, 3: 18, 4: 17, 5: 14, 6: 12, 7: 12, 8: 12, 9: 12})

    # -------------------------------------------------------------------------
    # SHEET 3: Replay Case Matrix
    # -------------------------------------------------------------------------
    case_hdrs = ["Case ID", "Arm", "Runs", "Successes", "Success Rate", "Avg Steps", "goto", "observe", "wait", "click", "Tokens In", "Failure Modes"]
    _add_banner(
        ws_cases,
        len(case_hdrs),
        "Replay Case Matrix — Per-Case × Per-Arm Breakdown",
        "Identical recorded snapshots served to all three arms. Tool-mix columns expose where wait/observe/click loops diverge.",
    )
    ws_cases.row_dimensions[3].height = 25
    for c_idx, h in enumerate(case_hdrs, start=1):
        c = ws_cases.cell(3, c_idx, h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = ALIGN_C
        c.border = BORDER_HDR

    cases_order = sorted({r.case_id for r in replay_records if r.case_id})
    rr = 4
    for ci, cid in enumerate(cases_order):
        for arm in ("baseline", "adk", "agent_framework"):
            sub = [r for r in replay_records if r.case_id == cid and r.framework == arm]
            if not sub:
                continue
            fails = Counter(r.failure_mode for r in sub)
            fill = FILL_ZEBRA if ci % 2 == 1 else FILL_WHITE
            vals = [
                cid, arm,
                f'=COUNTIFS(\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                f'=SUMIFS(\'Replay Raw Data\'!$I${raw_start}:$I${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                f'=IFERROR(D{rr}/C{rr},0)',
                f'=IFERROR(AVERAGEIFS(\'Replay Raw Data\'!$J${raw_start}:$J${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr}),0)',
                f'=SUMIFS(\'Replay Raw Data\'!$L${raw_start}:$L${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                f'=SUMIFS(\'Replay Raw Data\'!$M${raw_start}:$M${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                f'=SUMIFS(\'Replay Raw Data\'!$N${raw_start}:$N${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                f'=SUMIFS(\'Replay Raw Data\'!$O${raw_start}:$O${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                f'=SUMIFS(\'Replay Raw Data\'!$S${raw_start}:$S${raw_end},\'Replay Raw Data\'!$F${raw_start}:$F${raw_end},A{rr},\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},B{rr})',
                ", ".join(f"{k}:{v}" for k, v in sorted(fails.items())),
            ]
            ws_cases.row_dimensions[rr].height = 20
            for c_idx, v in enumerate(vals, start=1):
                c = ws_cases.cell(rr, c_idx, v)
                c.font = FONT_CELL_BOLD if c_idx in (1, 2) else FONT_CELL
                c.fill = fill
                c.border = BORDER_CELL
                if c_idx == 5:
                    c.alignment = ALIGN_R
                    c.number_format = "0.0%"
                elif c_idx == 6:
                    c.alignment = ALIGN_R
                    c.number_format = "0.0"
                elif c_idx in (3, 4, 7, 8, 9, 10, 11):
                    c.alignment = ALIGN_R
                    c.number_format = "#,##0"
                elif c_idx == 2:
                    c.alignment = ALIGN_C
                else:
                    c.alignment = ALIGN_L
            succ = sum(1 for r in sub if r.failure_mode == "success")
            sc = ws_cases.cell(rr, 5)
            if succ == len(sub):
                _style_status(sc, "success")
            elif succ == 0:
                _style_status(sc, "failed")
            else:
                _style_status(sc, "partial")
            rr += 1

    ws_cases.freeze_panes = "A4"
    _set_widths(ws_cases, {1: 24, 2: 17, 3: 7, 4: 10, 5: 13, 6: 10, 7: 7, 8: 9, 9: 7, 10: 7, 11: 11, 12: 34})

    # -------------------------------------------------------------------------
    # SHEET 2: Architecture & Runtime
    # -------------------------------------------------------------------------
    _add_banner(
        ws_arch,
        4,
        "Architecture & Runtime Differences (Code-Verified)",
        "Both arms run gemini-3.5-flash-lite (temperature=0.0), SHARED_SYSTEM_PROMPT, 11 universal tools, browser, and approval gate.",
    )
    ws_arch.row_dimensions[3].height = 25
    for c_idx, h in enumerate(["Dimension", "Google ADK (adk_agent.py)", "Microsoft Agent Framework (agent_framework_agent.py)", "Impact on Comparison"], start=1):
        c = ws_arch.cell(3, c_idx, h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = ALIGN_C
        c.border = BORDER_HDR

    arch_rows = [
        ("Package / Hosting", "google-adk (local, free Gemini key)", "agent-framework-core + agent-framework-gemini (MIT, local; NOT azure-ai-projects / paid Foundry)", "Zero hosted-service lock-in"),
        ("Model & Temperature", "gemini-3.5-flash-lite, temperature=0.0", "gemini-3.5-flash-lite, default_options={'temperature': 0.0}", "Constant model isolates orchestration"),
        ("Agent & Runner", "LlmAgent + Runner + InMemorySessionService", "Agent + GeminiChatClient", "Different internal loop & history handling"),
        ("Tool Wrapping", "google.adk.tools.FunctionTool (11 tools)", "@agent_framework.tool (11 tools)", "Same descriptions from tool_descriptions.py"),
        ("Text Streaming", "Event-streamed (runner.run_async) — live mid-run text", "Single-shot await (agent.run) — summary once at end", "Both stream every tool call live"),
        ("Screenshot Modality", "google.genai.types.Part (native PNG bytes)", "agent_framework.Content.from_data(png_bytes)", "Identical multimodal image modality"),
        ("Token Telemetry", "Summed per event.usage_metadata", "Read once from response.usage_details", "Now accumulated across continue segments"),
        ("Human Approval Wait", "Tracked via LiveApprovalGate.human_approval_wait_ms", "Same LiveApprovalGate.human_approval_wait_ms", "Subtracted from wall_ms -> agent_wall_ms"),
        ("Model Calls Count", "Incremented per usage-bearing event", "None (SDK omits count)", "Never fabricated on AF"),
        ("SDK Identifiers", "Records sdk_session_id & sdk_response_id", "Records sdk_response_id (session_id=None)", "Richer session tracing in ADK"),
        ("Prompt & Scope Rule", "SHARED_SYSTEM_PROMPT (strict requested category)", "SHARED_SYSTEM_PROMPT (identical object)", "Prevents unrequested tab wandering"),
        ("Verifier", "v1 strict proof rule + X/IG deleted-page markers", "Same verifier", "Fails closed to unknown when uncertain"),
    ]
    for i, vals in enumerate(arch_rows):
        rr = 4 + i
        fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
        ws_arch.row_dimensions[rr].height = 31
        for c_idx, v in enumerate(vals, start=1):
            c = ws_arch.cell(rr, c_idx, v)
            c.font = FONT_CELL_BOLD if c_idx == 1 else FONT_CELL
            c.fill = fill
            c.border = BORDER_CELL
            c.alignment = ALIGN_L
    ws_arch.freeze_panes = "A4"
    _set_widths(ws_arch, {1: 23, 2: 40, 3: 44, 4: 36})

    # -------------------------------------------------------------------------
    # SHEET 1: Executive Summary
    # -------------------------------------------------------------------------
    _add_banner(
        ws_exec,
        12,
        "Terminator v2 — Google ADK vs Microsoft Agent Framework Comparison",
        "Constant model: gemini-3.5-flash-lite (temperature=0.0)  •  11 universal tools  •  Replay and Live strictly separated",
    )
    ws_exec.merge_cells("A4:L4")
    sc = ws_exec.cell(
        4, 1,
        "NOTE: Second arm uses open-source agent-framework + agent-framework-gemini (MIT, local, free Gemini key) — NOT paid Azure AI Foundry (azure-ai-projects). "
        + (f"WARNING: {zero_call_llm_count} old LLM replay row(s) recorded 0 tool calls (likely free-tier 429 interruptions); re-run replay cleanly before citing final scores." if zero_call_llm_count else "Replay dataset has no 0-call LLM rows."),
    )
    sc.font = Font(name="Calibri", size=9.5, italic=True, color=AMBER_FG if zero_call_llm_count else BLUE_FG)
    sc.fill = FILL_AMBER if zero_call_llm_count else FILL_BLUE
    sc.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    sc.border = BORDER_CELL
    for col_i in range(2, 13):
        ws_exec.cell(4, col_i).fill = FILL_AMBER if zero_call_llm_count else FILL_BLUE
        ws_exec.cell(4, col_i).border = BORDER_CELL
    ws_exec.row_dimensions[4].height = 30

    ws_exec.cell(6, 1, "1. Controlled Replay Benchmark Summary (formula-driven from 'Replay Raw Data')").font = FONT_SEC
    ws_exec.row_dimensions[6].height = 22
    exec_hdrs = ["Arm", "Runs", "Successes", "Completion %", "Avg Steps", "Tool Calls", "Wasted", "goto", "observe", "wait", "click", "Tokens In"]
    ws_exec.row_dimensions[7].height = 26
    for c_idx, h in enumerate(exec_hdrs, start=1):
        c = ws_exec.cell(7, c_idx, h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.alignment = ALIGN_C
        c.border = BORDER_HDR

    for i, arm in enumerate(("baseline", "adk", "agent_framework")):
        rr = 8 + i
        fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
        ws_exec.row_dimensions[rr].height = 22
        fvals = [
            arm,
            f'=COUNTIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$I${raw_start}:$I${raw_end})',
            f'=IFERROR(C{rr}/B{rr},0)',
            f'=IFERROR(AVERAGEIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$J${raw_start}:$J${raw_end}),0)',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$J${raw_start}:$J${raw_end})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$K${raw_start}:$K${raw_end})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$L${raw_start}:$L${raw_end})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$M${raw_start}:$M${raw_end})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$N${raw_start}:$N${raw_end})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$O${raw_start}:$O${raw_end})',
            f'=SUMIF(\'Replay Raw Data\'!$C${raw_start}:$C${raw_end},A{rr},\'Replay Raw Data\'!$S${raw_start}:$S${raw_end})',
        ]
        for c_idx, v in enumerate(fvals, start=1):
            c = ws_exec.cell(rr, c_idx, v)
            c.font = FONT_CELL_BOLD if c_idx in (1, 4) else FONT_CELL
            c.fill = fill
            c.border = BORDER_CELL
            c.alignment = ALIGN_L if c_idx == 1 else ALIGN_R
            if c_idx == 4:
                c.number_format = "0.0%"
            elif c_idx == 5:
                c.number_format = "0.0"
            elif c_idx > 1:
                c.number_format = "#,##0"

    c_comp = BarChart()
    c_comp.type = "col"
    c_comp.title = "Replay Completion Rate by Arm"
    c_comp.y_axis.scaling.min = 0
    c_comp.y_axis.scaling.max = 1
    c_comp.y_axis.numFmt = "0%"
    c_comp.legend = None
    c_comp.style = 10
    c_comp.add_data(Reference(ws_exec, min_col=4, min_row=7, max_row=10), titles_from_data=True)
    c_comp.set_categories(Reference(ws_exec, min_col=1, min_row=8, max_row=10))
    c_comp.series[0].graphicalProperties.solidFill = ACCENT_TEAL
    c_comp.dataLabels = DataLabelList()
    c_comp.dataLabels.showVal = True
    c_comp.dataLabels.numFmt = "0.0%"
    c_comp.width = 14
    c_comp.height = 8.5
    ws_exec.add_chart(c_comp, "A12")

    c_mix = BarChart()
    c_mix.type = "col"
    c_mix.grouping = "clustered"
    c_mix.title = "Replay Tool Mix (goto / observe / wait / click)"
    c_mix.style = 10
    c_mix.add_data(Reference(ws_exec, min_col=8, max_col=11, min_row=7, max_row=10), titles_from_data=True)
    c_mix.set_categories(Reference(ws_exec, min_col=1, min_row=8, max_row=10))
    for s_idx, col_hex in enumerate((ACCENT_BLUE, ACCENT_INDIGO, "F59E0B", ACCENT_TEAL)):
        c_mix.series[s_idx].graphicalProperties.solidFill = col_hex
    c_mix.width = 16
    c_mix.height = 8.5
    ws_exec.add_chart(c_mix, "G12")

    # Section 2: Matched Live Pairs links
    ws_exec.cell(29, 1, "2. Matched Live Runs Summary (linked from 'Matched Live Pairs' — Decision Metrics Only)").font = FONT_SEC
    ws_exec.row_dimensions[29].height = 22
    ws_exec.merge_cells("I30:L30")
    ws_exec.row_dimensions[30].height = 24
    for c_idx, h in enumerate(["Pair", "Objective (short)", "ADK Steps", "AF Steps", "ADK Errors", "AF Errors", "ADK Tok In", "AF Tok In", "Caveat"], start=1):
        c = ws_exec.cell(30, c_idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUB
        c.alignment = ALIGN_C
        c.border = BORDER_HDR
    for col_i in (10, 11, 12):
        ws_exec.cell(30, col_i).fill = FILL_SUB
        ws_exec.cell(30, col_i).border = BORDER_HDR

    for i, pl in enumerate(pair_links):
        rr = 31 + i
        ws_exec.row_dimensions[rr].height = 22
        ws_exec.merge_cells(start_row=rr, start_column=9, end_row=rr, end_column=12)
        fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
        row_vals = [
            pl["label"], pl["obj"],
            f"='Matched Live Pairs'!B{pl['step_row']}", f"='Matched Live Pairs'!C{pl['step_row']}",
            f"='Matched Live Pairs'!B{pl['err_row']}", f"='Matched Live Pairs'!C{pl['err_row']}",
            f"='Matched Live Pairs'!B{pl['tok_row']}", f"='Matched Live Pairs'!C{pl['tok_row']}",
            pl["caveat"],
        ]
        for c_idx, v in enumerate(row_vals, start=1):
            c = ws_exec.cell(rr, c_idx, v)
            c.font = FONT_CELL_BOLD if c_idx == 1 else FONT_CELL
            c.fill = fill
            c.border = BORDER_CELL
            if c_idx in (3, 4, 5, 6, 7, 8):
                c.alignment = ALIGN_R
                c.number_format = "#,##0"
            else:
                c.alignment = ALIGN_L
        for col_i in (10, 11, 12):
            ws_exec.cell(rr, col_i).fill = fill
            ws_exec.cell(rr, col_i).border = BORDER_CELL

    _set_widths(ws_exec, {1: 16, 2: 26, 3: 11, 4: 13, 5: 10, 6: 10, 7: 9, 8: 8, 9: 9, 10: 8, 11: 8, 12: 12})

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Export ADK vs Agent Framework comparison to Excel.")
    parser.add_argument("--records-path", type=Path, default=DEFAULT_RECORDS_PATH)
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT_PATH)
    parser.add_argument("--include-supabase", action="store_true", help="Include read-only live runs from Supabase.")
    args = parser.parse_args()

    replay_records = load_records(args.records_path)
    live_runs = fetch_live_runs_readonly() if args.include_supabase else []
    saved = build_comparison_workbook(replay_records, live_runs, out_path=args.out)
    print(f"Saved {saved} (replay_rows={len(replay_records)}, live_rows={len(live_runs)})")


if __name__ == "__main__":
    main()
