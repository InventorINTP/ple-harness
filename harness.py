# Copyright 2026 Google LLC
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     http://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.

"""Pi coding agent harness with a deliverable guard (derived from the template).

Base: the organizers' Pi harness (`@earendil-works/pi-coding-agent`), one
headless Pi session per task, tools routed to the task container through
`taskbridge.Relay`. Everything in the "Changes" list below is this entry's own
addition; the rest is the template.

Changes:
  1. `NOTE`: a task-agnostic work protocol (inventory, write early, verify, state
     assumptions in the final message).
  2. `verifykit/`: stdlib-only helper scripts copied into the task container
     (`/tmp/ple`) for the agent to call by choice.
  3. Deliverable guard: after Pi exits, extract the file paths the instruction
     names, check that they exist and are non-empty in the task container, and
     if some are missing (or Pi stopped without an answer) and time remains,
     start ONE more Pi pass told what is missing. A fallback final message is
     built if Pi never produced one.

No task ids, task names, or task-specific answers appear anywhere in this file.
"""

from __future__ import annotations

import asyncio
import json
import os
import pathlib
import re
import shlex
import shutil
import subprocess
import tempfile
from typing import Any

import taskbridge

HERE = pathlib.Path(__file__).resolve().parent
# npm ci, from package-lock.json
PI = shutil.which("pi") or str(HERE / "node_modules" / ".bin" / "pi")
# pi's --thinking level: off, minimal, low, medium, high, xhigh or max.
# Overridable from submission.yaml `env` so a cost/score sweep needs no code edit.
THINKING = os.environ.get("PLE_THINKING", "max")
# stop pi this long before the deadline (less on short tasks) so its answer
# arrives
STOP_BEFORE_SEC = 90
CATALOG_TIMEOUT_SEC = 30
# Deliverable guard: a second pass starts only if at least this much time is
# left, and it is given the whole remainder (minus the usual stop margin).
RESUME_MIN_LEFT_SEC = int(os.environ.get("PLE_RESUME_MIN_LEFT_SEC", "1200"))
MAX_RESUME_PASSES = int(os.environ.get("PLE_MAX_RESUME", "1"))
# Request features the Google Cloud route for Claude refuses. pi leaves them
# out, and the Anthropic API works without them too.
COMPAT = {
    "supportsStrictTools": False,
    "supportsMidConvoEffort": False,
    "supportsMidConvoSystemMessages": False,
    "supportsMidConvoToolChanges": False,
}
# A model pi's catalog does not know gets these limits; tune them for yours.
UNKNOWN_MODEL = {"input": ["text"], "contextWindow": 128000, "maxTokens": 16384}

NOTE = (
    "You are working on an engineering task. Your tools act on the task's Linux"
    " container, whose working directory is {workdir}; it has no internet"
    " access.\n\n"
    "Work protocol:\n"
    "1. Read the whole instruction first. List every deliverable it asks for:"
    " exact path, file name, and format. Also list every explicit constraint"
    " (limits, units, codes or standards, naming rules).\n"
    "2. Inventory the input files before analysing them (`ls -R`, file types,"
    " sizes). If a file cannot be read with one tool, try another (text"
    " extraction, a Python library, `unzip -l`, `strings`) before giving up on"
    " it. When two documents disagree, say which you followed and why.\n"
    "3. Write a first, complete-but-rough version of EVERY deliverable early,"
    " at the exact required path. Refine afterwards. A missing file scores"
    " zero; an imperfect file can still score.\n"
    "4. Verify what you wrote by re-reading the files from disk: units,"
    " arithmetic (recompute totals independently), cell formulas versus pasted"
    " values, required fields and sheet or section names, and each constraint"
    " from step 1, one by one. Fix and re-check.\n"
    "5. Helper scripts are in /tmp/ple (if present): `python3"
    " /tmp/ple/xlsx_audit.py <file.xlsx>` reports formulas, hardcoded numbers,"
    " error cells, and cells without cached values.\n"
    "6. Keep an eye on time. Do not start a large new analysis in the last"
    " minutes; make sure every deliverable is saved.\n"
    "7. When done, reply with a short summary: what you delivered and where,"
    " the key numbers, and every assumption or judgement call that could change"
    " the result. Do not claim a check you did not run."
)

RESUME_NOTE = (
    "\n\nThis is a RESUMED attempt. An earlier attempt ran in this same"
    " container and its files are still in {workdir}. Inspect them first; do"
    " not start from scratch.\n"
    "{problems}\n"
    "Priority: make every required deliverable exist at its exact path, then"
    " verify, then finish with the summary."
)

# File extensions that can be a deliverable.
EXTS = (
    "docx|xlsx|xlsm|pdf|pptx|md|txt|csv|json|zip|py|ifc|dxf|png|jpg|html|xml|"
    "yaml|yml|dwg|svg|tex"
)
# A path-like token: optional leading slash, directories, then name.ext.
PATH_RE = re.compile(
    rf"(?<![\w/.\-])((?:/)?(?:[\w.\-]+/)+[\w.\-]+\.(?:{EXTS}))(?![\w/])",
    re.IGNORECASE,
)


def expected_paths(instruction: str, workdir: str) -> list[str]:
  """Extracts the file paths the instruction names, resolved against `workdir`.

  Only tokens with a directory part and a known extension count; templates
  such as `<id>`, `{name}` or `*` are skipped.

  Args:
    instruction: The task instruction text.
    workdir: The task's working directory.

  Returns:
    Unique absolute paths in order of first mention.
  """
  seen: dict[str, None] = {}
  for match in PATH_RE.finditer(instruction):
    raw = match.group(1)
    if any(c in raw for c in "<>{}*$"):
      continue
    path = raw if raw.startswith("/") else f"{workdir.rstrip('/')}/{raw}"
    seen.setdefault(path, None)
  return list(seen)


async def missing_deliverables(
    session: taskbridge.Session, paths: list[str]
) -> list[str]:
  """Returns the named paths that are absent or empty in the task container.

  Args:
    session: Active task session.
    paths: Absolute paths to check.

  Returns:
    The subset of `paths` that is not a non-empty file. Empty when `paths` is
    empty or the check itself fails (a failed check never blocks the task).
  """
  if not paths:
    return []
  script = "; ".join(
      f"[ -s {shlex.quote(p)} ] || echo MISSING {shlex.quote(p)}" for p in paths
  )
  try:
    result = await session.exec(script, timeout_sec=60)
  except (taskbridge.TaskError, OSError):
    return []
  missing = []
  for line in (result.get("output") or "").splitlines():
    if line.startswith("MISSING "):
      parts = shlex.split(line[len("MISSING "):])
      if parts:
        missing.append(parts[0])
  return missing


async def install_helpers(session: taskbridge.Session) -> None:
  """Copies `verifykit/*.py` into `/tmp/ple` in the task container.

  Failure is logged and ignored: the helpers are optional.

  Args:
    session: Active task session.
  """
  try:
    for script in sorted((HERE / "verifykit").glob("*.py")):
      await session.write_file(f"/tmp/ple/{script.name}", script.read_bytes())
  except (taskbridge.TaskError, OSError) as e:
    await session.log(f"helpers not installed: {e}")


def provider() -> tuple[str, dict[str, Any]]:
  """Returns the Pi provider name and its `models.json` entry.

  Returns:
    A tuple of `(provider_name, provider_config)`.
  """
  if os.environ.get("ANTHROPIC_BASE_URL"):
    return "anthropic", {
        "baseUrl": os.environ["ANTHROPIC_BASE_URL"],
        "api": "anthropic-messages",
        "apiKey": "$ANTHROPIC_API_KEY",
        "compat": COMPAT,
    }
  if os.environ.get("GOOGLE_GEMINI_BASE_URL"):
    return "google", {
        "baseUrl": os.environ["GOOGLE_GEMINI_BASE_URL"] + "/v1beta",
        "api": "google-generative-ai",
        "apiKey": "$GEMINI_API_KEY",
    }
  return "model", {
      "baseUrl": os.environ["MODEL_BASE_URL"],
      "api": "openai-completions",
      "apiKey": "$MODEL_API_KEY",
  }


def in_catalog(name: str, model: str, env: dict[str, str]) -> bool:
  """Checks whether Pi's built-in model catalog recognizes `model`.

  If the probe hangs beyond `CATALOG_TIMEOUT_SEC` or fails, returns `False` so
  the model is configured explicitly with `UNKNOWN_MODEL` limits.

  Args:
    name: Provider name (`anthropic`, `google`, or `model`).
    model: Model identifier string.
    env: Subprocess environment variables for the Pi CLI probe.

  Returns:
    `True` if `(name, model)` appears in `pi --list-models`, else `False`.
  """
  try:
    out = subprocess.run(
        [PI, "--offline", "--list-models", model],
        env=env,
        capture_output=True,
        text=True,
        timeout=CATALOG_TIMEOUT_SEC,
        check=False,
    ).stdout
  except (subprocess.TimeoutExpired, OSError):
    return False
  return any(line.split()[:2] == [name, model] for line in out.splitlines())


def configure(
    agent_dir: pathlib.Path,
    relay: taskbridge.Relay,
    session: taskbridge.Session,
    env: dict[str, str],
) -> tuple[str, str]:
  """Writes Pi's model, settings, and MCP configuration files for a task.

  Args:
    agent_dir: Directory where Pi reads its configuration files.
    relay: Local HTTP relay for the task container and its MCP servers.
    session: Active task session.
    env: Environment dictionary passed to Pi subprocesses.

  Returns:
    A tuple of `(provider_name, model_name)`.
  """
  model = os.environ["MODEL_NAME"]
  name, config = provider()
  models = agent_dir / "models.json"
  # `pi --list-models` reads the provider here
  models.write_text(json.dumps({"providers": {name: config}}))
  if not in_catalog(name, model, env):
    config["models"] = [{"id": model, "name": model, **UNKNOWN_MODEL}]
    models.write_text(json.dumps({"providers": {name: config}}))
  settings = {
      "defaultProjectTrust": "never",
      "quietStartup": True,
      "cacheWarming": "off",
      "retry": {"maxRetries": 6, "maxAgentDelayMs": 60000},
  }
  (agent_dir / "settings.json").write_text(json.dumps(settings))
  servers = {
      s["name"]: {"url": relay.mcp_url(s["name"]), "timeout": 300}
      for s in session.mcp_servers
  }
  (agent_dir / "mcp.json").write_text(json.dumps({"mcpServers": servers}))
  return name, model


class Run:
  """Tracks JSON stream events from a single Pi subprocess run."""

  def __init__(self, session: taskbridge.Session, model: str):
    self.session, self.model, self.replies = session, model, 0
    self.text = ""  # last non-empty assistant text of this pass

  async def on_event(self, event: dict[str, Any]) -> None:
    """Processes a parsed JSON event from Pi, updating final message and usage.

    Args:
      event: Decoded JSON event dictionary from Pi's stdout stream.
    """
    kind, message = event.get("type"), event.get("message") or {}
    if kind == "message_end" and message.get("role") == "assistant":
      self.replies += 1
      text = "\n".join(
          b.get("text", "")
          for b in message.get("content") or []
          if b.get("type") == "text"
      )
      if text.strip():
        self.text = text.strip()
        self.session.final_message = self.text
      if message.get("stopReason") == "error":
        await self.session.log(
            f"pi: model error: {message.get('errorMessage')}"
        )
      # input_tokens counts cached prompt tokens too
      u = message.get("usage") or {}
      await self.session.usage(
          self.model,
          input_tokens=u.get("input", 0)
          + u.get("cacheRead", 0)
          + u.get("cacheWrite", 0),
          output_tokens=u.get("output", 0),
          cache_read_tokens=u.get("cacheRead", 0),
      )
    elif kind == "tool_execution_start":
      await self.session.log(
          f"pi: {event.get('toolName')} {json.dumps(event.get('args'))[:300]}"
      )
    elif kind in ("auto_retry_start", "compaction_start"):
      await self.session.log(f"pi: {kind} {json.dumps(event)[:300]}")

  async def on_line(self, line: bytes) -> None:
    """Parses a raw stdout line from Pi as JSON and forwards it to `on_event`.

    Args:
      line: Raw line bytes emitted by Pi.
    """
    try:
      event = json.loads(line)
    except ValueError:
      return
    if isinstance(event, dict):
      await self.on_event(event)


async def run_pass(
    session: taskbridge.Session,
    instruction: str,
    note: str,
    label: str,
) -> tuple[Run, taskbridge.Finished]:
  """Runs one headless Pi session and returns its tracker and exit status.

  Args:
    session: Active task session.
    instruction: Text fed to Pi on standard input.
    note: System-prompt addition.
    label: Short name of this pass for the task log.

  Returns:
    A tuple of the `Run` tracker and the `Finished` process status.
  """
  with tempfile.TemporaryDirectory(
      prefix="pi-",
      dir=os.environ.get("HOME") or None,
      ignore_cleanup_errors=True,
  ) as scratch:
    agent_dir, work = (
        pathlib.Path(scratch) / "agent",
        pathlib.Path(scratch) / "work",
    )
    agent_dir.mkdir()
    work.mkdir()
    async with taskbridge.Relay(session) as relay:
      env = relay.env()
      env.update(
          PI_CODING_AGENT_DIR=str(agent_dir),
          PI_OFFLINE="1",
          PI_SKIP_VERSION_CHECK="1",
          PI_TELEMETRY="0",
          NODE_NO_WARNINGS="1",
          TASK_WORKDIR=session.workdir,
      )
      name, model = await asyncio.to_thread(
          configure, agent_dir, relay, session, env
      )
      argv = [
          PI,
          "--print",
          "--mode",
          "json",
          "--no-session",
          "-nc",
          "-ns",
          "-np",
          "-na",
          "-e",
          str(HERE / "task-tools.ts"),
          "--provider",
          name,
          "--model",
          model,
          "--thinking",
          THINKING,
          "--append-system-prompt",
          note,
      ]
      run = Run(session, model)
      await session.log(f"pass {label}: start, time left {session.time_left()}")
      done = await taskbridge.run_process(
          argv,
          session,
          env=env,
          cwd=str(work),
          on_line=run.on_line,
          stdin=instruction.encode(),
          stop_before_sec=STOP_BEFORE_SEC,
          log_prefix="pi: ",
      )
  return run, done


def fallback_message(present: list[str], missing: list[str]) -> str:
  """Builds an honest final message when the model never produced one.

  Args:
    present: Named paths that exist and are non-empty.
    missing: Named paths that are absent or empty.

  Returns:
    A short plain-text summary that states what is and is not on disk.
  """
  lines = ["Automated note: the agent stopped without a final summary."]
  if present:
    lines.append("Files present: " + ", ".join(present))
  if missing:
    lines.append("Files named in the instruction but NOT present: "
                 + ", ".join(missing))
  lines.append("No further checks were performed by the harness.")
  return "\n".join(lines)


async def solve(session: taskbridge.Session) -> str:
  """Runs Pi on a task, with a deliverable guard, and returns the final message.

  Args:
    session: Active task session.

  Returns:
    The final message produced by Pi, or an honest fallback.

  Raises:
    RuntimeError: If Pi exits before the model produces any assistant reply in
      the first pass.
  """
  await install_helpers(session)
  paths = expected_paths(session.instruction, session.workdir)
  note = NOTE.format(workdir=session.workdir)
  run, done = await run_pass(session, session.instruction, note, "1")
  if not run.replies:
    raise RuntimeError(
        f"pi exited with {done.code} before the model answered:"
        f" {done.stderr[-2000:]}"
    )
  for attempt in range(MAX_RESUME_PASSES):
    if session.cancelled.is_set():
      break
    missing = await missing_deliverables(session, paths)
    no_answer = not run.text
    if not missing and not no_answer:
      break
    left = session.time_left()
    if left is not None and left < RESUME_MIN_LEFT_SEC:
      await session.log(f"guard: {len(missing)} missing, too little time left")
      break
    problems = []
    if missing:
      problems.append("Missing or empty deliverables: " + ", ".join(missing))
    if no_answer:
      problems.append(
          "The earlier attempt ended without a final summary, so it may have"
          " been cut off mid-work."
      )
    await session.log(f"guard: resuming ({'; '.join(problems)})"[:1500])
    resume = RESUME_NOTE.format(
        workdir=session.workdir, problems="\n".join(problems)
    )
    run, done = await run_pass(
        session,
        session.instruction,
        note + resume,
        f"resume{attempt + 1}",
    )
  if not session.final_message or not run.text:
    missing = await missing_deliverables(session, paths)
    present = [p for p in paths if p not in missing]
    session.final_message = session.final_message or fallback_message(
        present, missing
    )
  return session.final_message
