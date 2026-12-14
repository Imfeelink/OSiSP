#!/usr/bin/env python3
"""Correctness checks for Lab 4 (variant 13, STUDENT_ID = 61).

Runs several configurations and verifies:
  * exit code 0;
  * zero invariant violations;
  * attempts == (readers + writers) * ops;
  * successes + timeouts == attempts;
  * reader/writer successes sum to total successes;
  * maxConcurrentAccess == 1 (one Mutex => no parallel access).
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EXE = ROOT / "lab4.exe"

CASES = [
    ("Стандартная конфигурация, 10 мс",
     ["--readers", "3", "--writers", "2", "--records", "100",
      "--ops", "200", "--seed", "1", "--timeout-ms", "10"]),
    ("Стандартная конфигурация, 100 мс",
     ["--readers", "3", "--writers", "2", "--records", "100",
      "--ops", "200", "--seed", "1", "--timeout-ms", "100"]),
    ("Индивидуальная конфигурация, 10 мс",
     ["--individual", "--timeout-ms", "10"]),
    ("Высокая конкуренция: 6 читателей, 3 писателя",
     ["--readers", "6", "--writers", "3", "--records", "100",
      "--ops", "100", "--seed", "6917", "--timeout-ms", "5"]),
    ("Нулевые длительности операций",
     ["--readers", "2", "--writers", "1", "--records", "10",
      "--ops", "50", "--seed", "7", "--timeout-ms", "0",
      "--read-ms", "0", "--write-ms", "0"]),
]


def check(name: str, args: list[str]) -> None:
    # Пишем результат рядом с тестами: дочернему процессу может быть запрещена
    # запись в системный TEMP-каталог (например, при запуске в песочнице).
    with tempfile.TemporaryDirectory(dir=str(ROOT / "tests")) as td:
        json_path = Path(td) / "result.json"
        proc = subprocess.run(
            [str(EXE), *args, "--quiet", "--json", str(json_path)],
            cwd=str(ROOT), capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=300,
        )
        if proc.returncode != 0:
            raise AssertionError(f"{name}: exit code {proc.returncode}\n{proc.stdout}\n{proc.stderr}")
        data = json.loads(json_path.read_text(encoding="utf-8"))

        expected_attempts = (data["readers"] + data["writers"]) * data["opsPerParticipant"]
        errors = []
        if data["violations"]["total"] != 0:
            errors.append(f"violations={data['violations']}")
        if data["attempts"] != expected_attempts:
            errors.append(f"attempts={data['attempts']} expected={expected_attempts}")
        if data["successes"] + data["timeouts"] != data["attempts"]:
            errors.append("successes + timeouts != attempts")
        if data["readerSuccesses"] + data["writerSuccesses"] != data["successes"]:
            errors.append("readerSuccesses + writerSuccesses != successes")
        if data["readerTimeouts"] + data["writerTimeouts"] != data["timeouts"]:
            errors.append("readerTimeouts + writerTimeouts != timeouts")
        if data["maxConcurrentAccess"] != 1:
            errors.append(f"maxConcurrentAccess={data['maxConcurrentAccess']} != 1")
        if errors:
            raise AssertionError(f"{name}: " + "; ".join(errors))

        print(f"OK  {name}: successes={data['successes']} "
              f"timeouts={data['timeouts']} violations=0 maxConcurrent=1")


def main() -> int:
    if not EXE.exists():
        print(f"Not found: {EXE}. Run build.bat first.", file=sys.stderr)
        return 1
    for name, args in CASES:
        check(name, args)
    print("ALL TESTS PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
