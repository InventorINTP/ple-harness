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

"""Audits an .xlsx with the standard library only (no openpyxl needed).

Usage: python3 xlsx_audit.py FILE.xlsx

Per sheet it reports: formula cells, numeric cells that are NOT formulas,
error cells (#REF!, #DIV/0!, ...), and formula cells with no cached value
(the file was written but never recalculated, so viewers that do not recalc
show blanks). It does not recalculate anything and says nothing about whether
the numbers are right; it only finds structural problems.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def sheet_names(z: zipfile.ZipFile) -> list[tuple[str, str]]:
  """Returns `(sheet name, part path)` pairs in workbook order."""
  wb = ET.fromstring(z.read("xl/workbook.xml"))
  rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
  target = {r.get("Id"): r.get("Target") for r in rels}
  out = []
  for s in wb.find("m:sheets", NS):
    rid = s.get(f"{{{NS['r']}}}id")
    t = target.get(rid, "")
    t = t.lstrip("/")
    out.append((s.get("name"), t if t.startswith("xl/") else f"xl/{t}"))
  return out


def audit(path: str) -> dict:
  """Audits the workbook at `path` and returns a JSON-serializable report."""
  report: dict = {"file": path, "sheets": []}
  with zipfile.ZipFile(path) as z:
    shared: list[str] = []
    if "xl/sharedStrings.xml" in z.namelist():
      root = ET.fromstring(z.read("xl/sharedStrings.xml"))
      shared = ["".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t"))
                for si in root.findall("m:si", NS)]
    for name, part in sheet_names(z):
      root = ET.fromstring(z.read(part))
      formulas = hard_numbers = no_cache = 0
      errors: list[str] = []
      no_cache_cells: list[str] = []
      for c in root.iter(f"{{{NS['m']}}}c"):
        ref, typ = c.get("r"), c.get("t")
        f, v = c.find("m:f", NS), c.find("m:v", NS)
        val = v.text if v is not None else None
        if typ == "s" and val is not None and val.isdigit():
          val = shared[int(val)] if int(val) < len(shared) else val
        if val in ERRORS or (typ == "e" and val):
          errors.append(f"{ref}={val}")
        if f is not None:
          formulas += 1
          if v is None or val in (None, ""):
            no_cache += 1
            if len(no_cache_cells) < 10:
              no_cache_cells.append(ref)
        elif v is not None and typ in (None, "n") and val is not None:
          if re.fullmatch(r"-?\d+(\.\d+)?([eE][-+]?\d+)?", val):
            hard_numbers += 1
      report["sheets"].append({
          "sheet": name,
          "formula_cells": formulas,
          "hardcoded_numeric_cells": hard_numbers,
          "formulas_without_cached_value": no_cache,
          "examples_without_cached_value": no_cache_cells,
          "error_cells": errors[:20],
      })
  return report


if __name__ == "__main__":
  if len(sys.argv) != 2:
    sys.exit("usage: xlsx_audit.py FILE.xlsx")
  try:
    print(json.dumps(audit(sys.argv[1]), indent=2))
  except (zipfile.BadZipFile, KeyError, ET.ParseError, OSError) as e:
    sys.exit(f"not a readable .xlsx: {e}")
