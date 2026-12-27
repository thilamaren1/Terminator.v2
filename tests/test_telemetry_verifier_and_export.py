"""Tests for cumulative continue totals, approval wait timing, real-platform verifier markers,
persistent run_messages, and reusable Excel comparison export.
"""

from __future__ import annotations

import asyncio
from datetime import timedelta

import httpx
import pytest
from openpyxl import load_workbook

from backend.agents.approval_gate import LiveApprovalGate
from backend.agents.base import AgentRunResult
from backend.agents.events import RunEventBus
from backend.agents.verifier import _NOT_FOUND_MARKERS, _derive_profile_url, _verify_single_target
from backend.api.app import _build_run_totals, create_app
from backend.bench.export_excel import build_comparison_workbook
from backend.bench.record import load_records
from backend.db.models import RunMessageRecord, RunRecord, RunStepRecord, utc_now
from backend.db.repository import MemoryRunRepository
from backend.tools.browser import BrowserSession
from backend.tools.models import RemovalTarget
from pathlib import Path


def test_build_run_totals_accumulates_across_continue_and_flags_partial() -> None:
    run_id = "r1"
    steps = [
        RunStepRecord(run_id=run_id, step_index=1, tool="goto", outcome="ok", latency_ms=100),
        RunStepRecord(run_id=run_id, step_index=2, tool="wait", outcome="ok", latency_ms=1500),
        RunStepRecord(run_id=run_id, step_index=3, tool="observe", outcome="ok", latency_ms=50),
    ]
    seg1 = _build_run_totals(
        steps[:1],
        {},
        human_approval_wait_ms=5000,
        segment_wall_ms=12000,
        is_continuation=False,
        result=AgentRunResult(summary="s1", tokens_in=1000, tokens_out=50, model_calls=2),
    )
    assert seg1["tokens_in"] == 1000
    assert seg1["tokens_out"] == 50
    assert seg1["tokens_partial"] is False
    assert seg1["resume_count"] == 0
    assert seg1["agent_wall_ms"] == 7000

    # Continuation segment adds tokens, human wait, wall time, resume count, and tool mix!
    seg2 = _build_run_totals(
        steps,
        seg1,
        human_approval_wait_ms=3000,
        segment_wall_ms=10000,
        is_continuation=True,
        result=AgentRunResult(summary="s2", tokens_in=2500, tokens_out=120, model_calls=3),
    )
    assert seg2["tokens_in"] == 3500
    assert seg2["tokens_out"] == 170
    assert seg2["model_calls"] == 5
    assert seg2["tokens_partial"] is False
    assert seg2["resume_count"] == 1
    assert seg2["human_approval_wait_ms"] == 8000
    assert seg2["wall_ms"] == 22000
    assert seg2["agent_wall_ms"] == 14000
    assert seg2["tool_counts"] == {"goto": 1, "wait": 1, "observe": 1}

    # Crashed continuation preserves prior tokens and flags partial=True.
    seg3 = _build_run_totals(
        steps,
        seg2,
        human_approval_wait_ms=0,
        segment_wall_ms=2000,
        is_continuation=True,
        result=None,
    )
    assert seg3["tokens_in"] == 3500
    assert seg3["tokens_partial"] is True
    assert seg3["resume_count"] == 2


@pytest.mark.asyncio
async def test_approval_gate_tracks_human_approval_wait_ms() -> None:
    repo = MemoryRunRepository()
    run = repo.create_run(RunRecord(framework="adk", model_version="test", objective="wait-test"))
    gate = LiveApprovalGate(run_id=run.id, repo=repo, event_bus=RunEventBus())

    task = asyncio.create_task(
        gate.request_removal([RemovalTarget(url="https://x.com/u/status/1", platform="x", description="d")])
    )
    await asyncio.sleep(0.08)
    appr = repo.list_approvals(run.id)[0]
    await gate.resolve(appr.id, "approved")
    await task

    assert gate.human_approval_wait_ms >= 50


def test_verifier_profile_derivation_and_real_platform_markers() -> None:
    assert _derive_profile_url("https://x.com/suizues/status/12345") == "https://x.com/suizues"
    assert _derive_profile_url("https://www.instagram.com/inzone582026/p/DhSdBMoOPfB/") == (
        "https://www.instagram.com/inzone582026/"
    )
    assert _derive_profile_url("https://x.com/i/status/12345") is None
    assert _derive_profile_url("https://www.instagram.com/p/DhSdBMoOPfB/") is None
    assert "hmm...this page doesn't exist" in _NOT_FOUND_MARKERS
    assert "the link you followed may be broken" in _NOT_FOUND_MARKERS


@pytest.mark.asyncio
async def test_verifier_real_deleted_text_without_profile_stays_unknown(tmp_path) -> None:
    gone = tmp_path / "x_gone.html"
    gone.write_text("<html><body><p>Hmm...this page doesn't exist.</p></body></html>", encoding="utf-8")
    async with BrowserSession(headless=True) as session:
        verdict, evidence = await _verify_single_target(session, gone.as_uri(), None)
        assert verdict == "unknown"
        assert "no profile_url" in evidence


@pytest.mark.asyncio
async def test_run_messages_persist_across_in_memory_cache_clear() -> None:
    repo = MemoryRunRepository()
    run = repo.create_run(
        RunRecord(framework="adk", model_version="test", objective="delete my posts", status="completed")
    )
    now = utc_now()
    repo.append_message(RunMessageRecord(run_id=run.id, role="user", text="delete my posts", created_at=now))
    repo.append_message(
        RunMessageRecord(
            run_id=run.id,
            role="assistant",
            text="Which platform should I work on?",
            created_at=now + timedelta(seconds=1),
        )
    )
    repo.append_message(
        RunMessageRecord(
            run_id=run.id,
            role="user",
            text="instagram",
            created_at=now + timedelta(seconds=2),
        )
    )

    app = create_app(repo=repo)
    # Simulate a backend restart where in-memory run_messages is empty!
    app.state.run_messages.clear()

    async with httpx.AsyncClient(transport=httpx.ASGITransport(app=app), base_url="http://testserver") as client:
        data = (await client.get(f"/api/runs/{run.id}")).json()

    assert [m["text"] for m in data["messages"]] == [
        "delete my posts",
        "Which platform should I work on?",
        "instagram",
    ]


def test_export_excel_generates_six_sheet_formula_workbook(tmp_path) -> None:
    records = load_records(Path("bench/records.jsonl"))
    out = tmp_path / "cmp.xlsx"
    saved = build_comparison_workbook(records, live_runs=[], out_path=out)
    assert saved.exists()
    wb = load_workbook(saved, data_only=False)
    assert wb.sheetnames == [
        "Executive Summary",
        "Architecture & Runtime",
        "Replay Case Matrix",
        "Matched Live Pairs",
        "Live Runs Log",
        "Replay Raw Data",
    ]
    ws_exec = wb["Executive Summary"]
    assert str(ws_exec["D8"].value).startswith("=IFERROR")
    assert "0-call" in str(ws_exec["A4"].value) or "0 tool calls" in str(ws_exec["A4"].value)
