#!/usr/bin/env python3
"""Build charts for Lab 4 from data/runs.csv.

Usage (from the lab root):
    python scripts/plot_results.py

Outputs:
    report/figures/fig1_throughput_vs_readers.png
    report/figures/fig2_timeouts_vs_timeout.png
    report/figures/fig3_avg_wait_vs_timeout.png
    report/figures/fig4_success_timeouts_main.png
and chart source data:
    data/fig1_data.csv, data/fig2_data.csv, data/fig3_data.csv, data/fig4_data.csv
"""

from __future__ import annotations

import csv
import statistics
from collections import defaultdict
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
RUNS_CSV = ROOT / "data" / "runs.csv"
DATA = ROOT / "data"
FIG_DIR = ROOT / "report" / "figures"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 11,
    "axes.unicode_minus": False,
})


def load_runs() -> dict[str, list[dict]]:
    if not RUNS_CSV.exists():
        raise SystemExit(f"Missing {RUNS_CSV}; run scripts/run_experiments.py first")
    grouped: dict[str, list[dict]] = defaultdict(list)
    with RUNS_CSV.open(encoding="utf-8") as f:
        for row in csv.DictReader(f):
            grouped[row["config_id"]].append(row)
    return grouped


def stats(rows: list[dict], field: str) -> tuple[float, float]:
    vals = [float(r[field]) for r in rows]
    mean = statistics.fmean(vals)
    std = statistics.stdev(vals) if len(vals) > 1 else 0.0
    return mean, std


def write_chart_csv(path: Path, rows: list[dict]) -> None:
    if not rows:
        return
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def main() -> int:
    grouped = load_runs()
    FIG_DIR.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------------
    # График 1: пропускная способность при разном числе читателей.
    # ------------------------------------------------------------------
    readers_series = [
        ("readers_1", 1),
        ("readers_2", 2),
        ("standard_t10", 3),
        ("readers_4", 4),
        ("readers_6", 6),
    ]
    rows1 = []
    for cfg_id, n_readers in readers_series:
        mean, std = stats(grouped[cfg_id], "throughput_ops_per_sec")
        mean_to, std_to = stats(grouped[cfg_id], "timeouts")
        rows1.append({
            "config_id": cfg_id,
            "readers": n_readers,
            "throughput_mean": f"{mean:.4f}",
            "throughput_std": f"{std:.4f}",
            "timeouts_mean": f"{mean_to:.4f}",
            "timeouts_std": f"{std_to:.4f}",
        })
    write_chart_csv(DATA / "fig1_data.csv", rows1)

    x1 = [r["readers"] for r in rows1]
    y1 = [float(r["throughput_mean"]) for r in rows1]
    e1 = [float(r["throughput_std"]) for r in rows1]

    fig, ax = plt.subplots(figsize=(8.0, 5.0))
    ax.errorbar(x1, y1, yerr=e1, marker="o", capsize=4, linewidth=2, color="#1f77b4")
    ax.set_xlabel("Число читателей (писателей всегда 2)")
    ax.set_ylabel("Успешных операций в секунду")
    ax.set_title("Пропускная способность при разном числе читателей\n"
                 "(один Mutex, тайм-аут 10 мс, 200 операций на участника)")
    ax.grid(True, alpha=0.3)
    ax.set_xticks(x1)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig1_throughput_vs_readers.png", dpi=150)
    plt.close(fig)

    # ------------------------------------------------------------------
    # График 2: количество тайм-аутов в зависимости от тайм-аута.
    # ------------------------------------------------------------------
    timeout_series = [
        ("standard_t10", 10),
        ("timeout_12", 12),
        ("timeout_14", 14),
        ("timeout_16", 16),
        ("timeout_18", 18),
        ("timeout_20", 20),
        ("timeout_25", 25),
        ("standard_t100", 100),
    ]
    rows2 = []
    for cfg_id, timeout in timeout_series:
        mean_to, std_to = stats(grouped[cfg_id], "timeouts")
        mean_s, std_s = stats(grouped[cfg_id], "successes")
        mean_w, std_w = stats(grouped[cfg_id], "avg_wait_ms")
        rows2.append({
            "config_id": cfg_id,
            "timeout_ms": timeout,
            "timeouts_mean": f"{mean_to:.4f}",
            "timeouts_std": f"{std_to:.4f}",
            "successes_mean": f"{mean_s:.4f}",
            "successes_std": f"{std_s:.4f}",
            "avg_wait_mean": f"{mean_w:.4f}",
            "avg_wait_std": f"{std_w:.4f}",
        })
    write_chart_csv(DATA / "fig2_data.csv", rows2)

    # По оси X — позиции конфигураций, а не абсолютные мс: значения 10...20
    # расположены близко и на линейной оси подписи сливаются.
    x2_pos = list(range(len(rows2)))
    x2_labels = [str(r["timeout_ms"]) for r in rows2]
    y2 = [float(r["timeouts_mean"]) for r in rows2]
    e2 = [float(r["timeouts_std"]) for r in rows2]

    fig, ax = plt.subplots(figsize=(8.0, 5.0))
    ax.errorbar(x2_pos, y2, yerr=e2, marker="o", capsize=4, linewidth=2, color="#d62728")
    ax.set_xlabel("Тайм-аут ожидания мьютекса, мс")
    ax.set_ylabel("Количество тайм-аутов (из 1000 попыток)")
    ax.set_title("Количество тайм-аутов в зависимости от времени ожидания\n"
                 "(3 читателя, 2 писателя, 200 операций на участника)")
    ax.grid(True, alpha=0.3)
    ax.set_xticks(x2_pos)
    ax.set_xticklabels(x2_labels)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig2_timeouts_vs_timeout.png", dpi=150)
    plt.close(fig)

    # ------------------------------------------------------------------
    # График 3: среднее время ожидания в зависимости от тайм-аута.
    # ------------------------------------------------------------------
    y3 = [float(r["avg_wait_mean"]) for r in rows2]
    e3 = [float(r["avg_wait_std"]) for r in rows2]

    fig, ax = plt.subplots(figsize=(8.0, 5.0))
    ax.errorbar(x2_pos, y3, yerr=e3, marker="o", capsize=4, linewidth=2, color="#2ca02c")
    ax.set_xlabel("Тайм-аут ожидания мьютекса, мс")
    ax.set_ylabel("Среднее время ожидания, мс")
    ax.set_title("Среднее время ожидания в зависимости от тайм-аута\n"
                 "(3 читателя, 2 писателя, 200 операций на участника)")
    ax.grid(True, alpha=0.3)
    ax.set_xticks(x2_pos)
    ax.set_xticklabels(x2_labels)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig3_avg_wait_vs_timeout.png", dpi=150)
    plt.close(fig)
    write_chart_csv(DATA / "fig3_data.csv", rows2)

    # ------------------------------------------------------------------
    # График 4: успешные операции и тайм-ауты для основных конфигураций.
    # ------------------------------------------------------------------
    main_series = [
        ("standard_t10", "Стандарт\n10 мс"),
        ("standard_t100", "Стандарт\n100 мс"),
        ("individual_t10", "Индивид.\n10 мс"),
        ("individual_t100", "Индивид.\n100 мс"),
    ]
    labels4, successes4, timeouts4 = [], [], []
    rows4 = []
    for cfg_id, label in main_series:
        mean_s, std_s = stats(grouped[cfg_id], "successes")
        mean_t, std_t = stats(grouped[cfg_id], "timeouts")
        labels4.append(label)
        successes4.append(mean_s)
        timeouts4.append(mean_t)
        rows4.append({
            "config_id": cfg_id,
            "label": label.replace("\n", " "),
            "successes_mean": f"{mean_s:.4f}",
            "successes_std": f"{std_s:.4f}",
            "timeouts_mean": f"{mean_t:.4f}",
            "timeouts_std": f"{std_t:.4f}",
        })
    write_chart_csv(DATA / "fig4_data.csv", rows4)

    fig, ax = plt.subplots(figsize=(8.0, 5.0))
    ax.bar(labels4, successes4, label="Успешные операции", color="#2ca02c")
    ax.bar(labels4, timeouts4, bottom=successes4, label="Тайм-ауты", color="#d62728")
    for i, (s, t) in enumerate(zip(successes4, timeouts4)):
        ax.text(i, s + t + 15, f"{s:.0f} / {t:.0f}", ha="center", fontsize=10)
    ax.set_ylabel("Количество попыток")
    ax.set_title("Успешные операции и тайм-ауты для основных конфигураций")
    ax.legend()
    ax.grid(True, axis="y", alpha=0.3)
    ax.set_ylim(0, max(successes4) + max(timeouts4) + 150)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig4_success_timeouts_main.png", dpi=150)
    plt.close(fig)

    print("Charts saved to", FIG_DIR)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
