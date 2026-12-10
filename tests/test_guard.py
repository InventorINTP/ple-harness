# Copyright 2026 Google LLC
# Licensed under the Apache License, Version 2.0 (see LICENSE).

"""Offline tests: path extraction, xlsx audit, and the resume guard logic.

Run from the repo root: `python -m pytest tests -q` (needs pytest, openpyxl).
These never call a model or Docker; Pi is replaced by a fake `run_pass`.
"""

import asyncio
import json
import os
import pathlib
import sys
import types

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "verifykit"))

import harness  # noqa: E402
import xlsx_audit  # noqa: E402


def test_expected_paths_basic():
  text = (
      "Write the memo to `output/memo.docx` and the table to /app/out/t.xlsx."
      " Do not touch input/data.csv. Template: output/<name>.pdf, see notes.txt."
  )
  got = harness.expected_paths(text, "/app")
  assert "/app/output/memo.docx" in got
  assert "/app/out/t.xlsx" in got
  assert "/app/input/data.csv" in got  # inputs are included; they exist anyway
  assert not any("<name>" in p for p in got)
  assert "/app/notes.txt" not in got  # no directory part


def test_expected_paths_dedup_and_order():
  got = harness.expected_paths("a/b.md then a/b.md then c/d.json", "/w/")
  assert got == ["/w/a/b.md", "/w/c/d.json"]


def test_fallback_message_is_honest():
  msg = harness.fallback_message(["/a/x.md"], ["/a/y.md"])
  assert "NOT present" in msg and "/a/y.md" in msg


def _make_xlsx(path):
  import openpyxl
  wb = openpyxl.Workbook()
  ws = wb.active
  ws["A1"], ws["A2"] = 2, 3
  ws["A3"] = "=A1+A2"       # openpyxl writes no cached value
  ws["A4"] = "=1/0"
  wb.save(path)


def test_xlsx_audit(tmp_path):
  p = tmp_path / "t.xlsx"
  _make_xlsx(p)
  rep = xlsx_audit.audit(str(p))
  s = rep["sheets"][0]
  assert s["formula_cells"] == 2
  assert s["hardcoded_numeric_cells"] == 2
  assert s["formulas_without_cached_value"] == 2  # never recalculated


class FakeSession:
  """Just enough of taskbridge.Session for `solve`."""

  def __init__(self, files_present):
    self.instruction = "Write output/report.docx and output/data.xlsx."
    self.workdir = "/app"
    self.final_message = ""
    self.cancelled = asyncio.Event()
    self.files = set(files_present)
    self.logs = []
    self._left = 20000.0

  def time_left(self):
    return self._left

  async def log(self, text):
    self.logs.append(text)

  async def write_file(self, path, data, append=False):
    return len(data)

  async def exec(self, command, timeout_sec=120):
    out = []
    for token in command.split("; "):
      path = token.split("'")[1] if "'" in token else token.split()[2]
      if path not in self.files:
        out.append(f"MISSING {path}")
    return {"ok": True, "output": "\n".join(out), "exit_code": 0}


def _run_solve(monkeypatch, session, passes):
  """`passes` is a list of (text, files_written_by_that_pass)."""
  calls = []

  async def fake_run_pass(sess, instruction, note, label):
    text, wrote = passes[len(calls)]
    calls.append((label, note))
    sess.files |= set(wrote)
    run = types.SimpleNamespace(replies=1, text=text)
    if text:
      sess.final_message = text
    return run, types.SimpleNamespace(code=0, stderr="", stopped=False)

  monkeypatch.setattr(harness, "run_pass", fake_run_pass)
  result = asyncio.run(harness.solve(session))
  return result, calls


def test_no_resume_when_complete(monkeypatch):
  s = FakeSession([])
  res, calls = _run_solve(
      monkeypatch, s,
      [("done", {"/app/output/report.docx", "/app/output/data.xlsx"})])
  assert len(calls) == 1 and res == "done"


def test_resume_when_missing(monkeypatch):
  s = FakeSession([])
  res, calls = _run_solve(
      monkeypatch, s,
      [("partial", {"/app/output/report.docx"}),
       ("all done", {"/app/output/data.xlsx"})])
  assert [c[0] for c in calls] == ["1", "resume1"]
  assert "/app/output/data.xlsx" in calls[1][1]  # resume note names the gap
  assert res == "all done"


def test_no_resume_when_little_time(monkeypatch):
  s = FakeSession([])
  s._left = 300.0
  res, calls = _run_solve(monkeypatch, s, [("partial", set())])
  assert len(calls) == 1
  assert any("too little time" in l for l in s.logs)


def test_resume_when_no_final_text(monkeypatch):
  s = FakeSession(["/app/output/report.docx", "/app/output/data.xlsx"])
  res, calls = _run_solve(monkeypatch, s, [("", set()), ("summary", set())])
  assert len(calls) == 2 and res == "summary"


def test_fallback_when_nothing_said(monkeypatch):
  s = FakeSession([])
  s._left = 100.0
  res, calls = _run_solve(monkeypatch, s, [("", set())])
  assert "Automated note" in res and "NOT present" in res
