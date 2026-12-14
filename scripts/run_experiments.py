#!/usr/bin/env python3
"""Run the Lab 4 experiments (3 runs per configuration) and save CSV/JSON data.

Usage (from the lab root):
    python scripts/run_experiments.py
"""

from __future__ import annotations

import csv
import json
import statistics
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EXE = ROOT / "lab4.exe"
DATA = ROOT / "data"
RAW = DATA / "raw"
RUNS_CSV = DATA / "runs.csv"
SUMMARY_CSV = DATA / "summary.csv"
RUNS_PER_CONFIG = 3

# Общие параметры: длительности операций и число записей фиксированы,
# меняются тайм-аут, число читателей, ops/seed (стандарт/индивидуальный).
READ_MS = 2
WRITE_MS = 5
RECORDS = 100
WRITERS = 2


def base_args(**kw) -> list[str]:
    values = {
        "readers": 3,
        "records": RECORDS,
        "ops": 200,
        "seed": 1,
        "timeout": 10,
        "read_ms": READ_MS,
        "write_ms": WRITE_MS,
        "writers": WRITERS,
    }
    values.update(kw)
    return [
        "--readers", str(values["readers"]),
        "--writers", str(values["writers"]),
        "--records", str(values["records"]),
        "--ops", str(values["ops"]),
        "--seed", str(values["seed"]),
        "--timeout-ms", str(values["timeout"]),
        "--read-ms", str(values["read_ms"]),
        "--write-ms", str(values["write_ms"]),
    ]


CONFIGS = [
    # Основные конфигурации: стандартные и индивидуальные параметры.
    {"id": "standard_t10", "group": "main", "desc": "Стандарт, тайм-аут 10 мс",
     "args": base_args(timeout=10)},
    {"id": "standard_t100", "group": "main", "desc": "Стандарт, тайм-аут 100 мс",
     "args": base_args(timeout=100)},
    {"id": "individual_t10", "group": "main", "desc": "Индивидуальные, тайм-аут 10 мс",
     "args": base_args(ops=505, seed=6917, timeout=10)},
    {"id": "individual_t100", "group": "main", "desc": "Индивидуальные, тайм-аут 100 мс",
     "args": base_args(ops=505, seed=6917, timeout=100)},

    # Серия для графика пропускной способности: меняем число читателей.
    {"id": "readers_1", "group": "readers", "desc": "1 читатель, 2 писателя",
     "args": base_args(readers=1)},
    {"id": "readers_2", "group": "readers", "desc": "2 читателя, 2 писателя",
     "args": base_args(readers=2)},
    {"id": "readers_4", "group": "readers", "desc": "4 читателя, 2 писателя",
     "args": base_args(readers=4)},
    {"id": "readers_6", "group": "readers", "desc": "6 читателей, 2 писателя",
     "args": base_args(readers=6)},

    # Серия для графиков тайм-аутов и времени ожидания.
    {"id": "timeout_12", "group": "timeout", "desc": "Тайм-аут 12 мс",
     "args": base_args(timeout=12)},
    {"id": "timeout_14", "group": "timeout", "desc": "Тайм-аут 14 мс",
     "args": base_args(timeout=14)},
    {"id": "timeout_16", "group": "timeout", "desc": "Тайм-аут 16 мс",
     "args": base_args(timeout=16)},
    {"id": "timeout_18", "group": "timeout", "desc": "Тайм-аут 18 мс",
     "args": base_args(timeout=18)},
    {"id": "timeout_20", "group": "timeout", "desc": "Тайм-аут 20 мс",
     "args": base_args(timeout=20)},
    {"id": "timeout_25", "group": "timeout", "desc": "Тайм-аут 25 мс",
     "args": base_args(timeout=25)},
]

FIELDS = [
    "config_id", "group", "description", "run",
    "readers", "writers", "records", "ops", "seed",
    "timeout_ms", "read_ms", "write_ms",
    "attempts", "successes", "timeouts",
    "reader_successes", "writer_successes",
    "reader_timeouts", "writer_timeouts",
    "avg_wait_ms", "avg_wait_success_ms", "max_wait_ms",
    "total_ms", "throughput_ops_per_sec", "max_concurrent_access",
    "violations_total", "violations_consistency",
    "violations_mutual_exclusion", "violations_abandoned",
    "violations_release", "violations_wait",
    "violations_accounting", "violations_resources",
    "exit_code", "json_file",
]

NUMERIC_MEAN_FIELDS = [
    "attempts", "successes", "timeouts",
    "reader_successes", "writer_successes",
    "reader_timeouts", "writer_timeouts",
    "avg_wait_ms", "avg_wait_success_ms", "max_wait_ms",
    "total_ms", "throughput_ops_per_sec", "max_concurrent_access",
    "violations_total",
]


def run_one(cfg: dict, run_no: int) -> dict:
    RAW.mkdir(parents=True, exist_ok=True)
    json_path = RAW / f"{cfg['id']}_run{run_no}.json"
    cmd = [str(EXE), *cfg["args"], "--quiet", "--json", str(json_path)]
    proc = subprocess.run(
        cmd, cwd=str(ROOT), capture_output=True, text=True,
        encoding="utf-8", errors="replace", timeout=300,
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"{cfg['id']} run {run_no} failed with code {proc.returncode}\n"
            f"stdout:\n{proc.stdout}\nstderr:\n{proc.stderr}"
        )
    data = json.loads(json_path.read_text(encoding="utf-8"))
    v = data["violations"]
    row = {
        "config_id": cfg["id"],
        "group": cfg["group"],
        "description": cfg["desc"],
        "run": run_no,
        "readers": data["readers"],
        "writers": data["writers"],
        "records": data["records"],
        "ops": data["opsPerParticipant"],
        "seed": data["seed"],
        "timeout_ms": data["timeoutMs"],
        "read_ms": data["readMs"],
        "write_ms": data["writeMs"],
        "attempts": data["attempts"],
        "successes": data["successes"],
        "timeouts": data["timeouts"],
        "reader_successes": data["readerSuccesses"],
        "writer_successes": data["writerSuccesses"],
        "reader_timeouts": data["readerTimeouts"],
        "writer_timeouts": data["writerTimeouts"],
        "avg_wait_ms": data["avgWaitMs"],
        "avg_wait_success_ms": data["avgWaitSuccessMs"],
        "max_wait_ms": data["maxWaitMs"],
        "total_ms": data["totalMs"],
        "throughput_ops_per_sec": data["throughputOpsPerSec"],
        "max_concurrent_access": data["maxConcurrentAccess"],
        "violations_total": v["total"],
        "violations_consistency": v["consistency"],
        "violations_mutual_exclusion": v["mutualExclusion"],
        "violations_abandoned": v["abandoned"],
        "violations_release": v["releaseFailures"],
        "violations_wait": v["waitFailures"],
        "violations_accounting": v["accounting"],
        "violations_resources": v["resources"],
        "exit_code": proc.returncode,
        "json_file": str(json_path.relative_to(ROOT)).replace("\\", "/"),
    }
    if row["violations_total"] != 0:
        raise RuntimeError(f"{cfg['id']} run {run_no}: invariant violations detected")
    if row["successes"] + row["timeouts"] != row["attempts"]:
        raise RuntimeError(f"{cfg['id']} run {run_no}: accounting mismatch")
    return row


def main() -> int:
    if not EXE.exists():
        print(f"Executable not found: {EXE}. Build it first (build.bat).", file=sys.stderr)
        return 1

    rows: list[dict] = []
    t0 = time.time()
    for cfg in CONFIGS:
        for run_no in range(1, RUNS_PER_CONFIG + 1):
            print(f"[{cfg['id']}] run {run_no}/{RUNS_PER_CONFIG} ...", flush=True)
            rows.append(run_one(cfg, run_no))

    with RUNS_CSV.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows(rows)

    by_config: dict[str, list[dict]] = {}
    for row in rows:
        by_config.setdefault(row["config_id"], []).append(row)

    summary_rows = []
    for cfg in CONFIGS:
        runs = by_config[cfg["id"]]
        first = runs[0]
        summary = {
            "config_id": cfg["id"],
            "group": cfg["group"],
            "description": cfg["desc"],
            "runs": len(runs),
            "readers": first["readers"],
            "writers": first["writers"],
            "records": first["records"],
            "ops": first["ops"],
            "seed": first["seed"],
            "timeout_ms": first["timeout_ms"],
            "read_ms": first["read_ms"],
            "write_ms": first["write_ms"],
        }
        for field in NUMERIC_MEAN_FIELDS:
            values = [float(r[field]) for r in runs]
            summary[field] = f"{statistics.fmean(values):.4f}"
        summary_rows.append(summary)

    with SUMMARY_CSV.open("w", newline="", encoding="utf-8") as f:
        fields = list(summary_rows[0].keys())
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(summary_rows)

    print(f"Done: {len(rows)} runs in {time.time() - t0:.1f} s")
    print(f"Saved: {RUNS_CSV}")
    print(f"Saved: {SUMMARY_CSV}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
