#!/usr/bin/env python3
"""Render Lab 4 diagrams to report/figures/.

Outputs:
    diagram_architecture.png  — architecture of the model
    diagram_states.png        — participant state transitions
    diagram_timeline.png      — waiting/working intervals parsed from
                                diagrams/sample_run.log (if the log exists)

Run from the lab root:
    python diagrams/render_diagrams.py
"""

from __future__ import annotations

import re
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
FIG_DIR = ROOT / "report" / "figures"
SAMPLE_LOG = ROOT / "diagrams" / "sample_run.log"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.unicode_minus": False,
})


def box(ax, x, y, w, h, text, fc="#e8f0fe", ec="#1f4e79", fs=9):
    patch = FancyBboxPatch(
        (x, y), w, h, boxstyle="round,pad=0.01,rounding_size=0.02",
        linewidth=1.3, edgecolor=ec, facecolor=fc, zorder=2,
    )
    ax.add_patch(patch)
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center",
            fontsize=fs, zorder=3, wrap=True)


def arrow(ax, p1, p2, text="", color="#444444", style="-|>", lw=1.3, fs=8,
          rad=0.0, offset=(0, 0)):
    arr = FancyArrowPatch(
        p1, p2, arrowstyle=style, mutation_scale=12,
        color=color, linewidth=lw, connectionstyle=f"arc3,rad={rad}", zorder=1,
    )
    ax.add_patch(arr)
    if text:
        mx = (p1[0] + p2[0]) / 2 + offset[0]
        my = (p1[1] + p2[1]) / 2 + offset[1]
        ax.text(mx, my, text, ha="center", va="center", fontsize=fs, color=color,
                bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.85))


def draw_architecture():
    fig, ax = plt.subplots(figsize=(10.0, 6.2))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    ax.set_title("Архитектура модели «Писатели–читатели» (вариант 13)", fontsize=12)

    participants = [
        ("Поток P1\nчитатель", 0.05, 0.79),
        ("Поток P2\nчитатель", 0.05, 0.63),
        ("Поток P3\nчитатель", 0.05, 0.47),
        ("Поток P4\nписатель", 0.05, 0.31),
        ("Поток P5\nписатель", 0.05, 0.15),
    ]
    for text, x, y in participants:
        box(ax, x, y, 0.20, 0.11, text, fc="#e8f0fe")
        arrow(ax, (x + 0.20, y + 0.055), (0.42, 0.53), "", color="#777777", lw=1.0)

    box(ax, 0.42, 0.40, 0.18, 0.26,
        "Мьютекс (Mutex)\n\nWaitForSingleObject(\nhMutex, timeout)\n\nReleaseMutex()",
        fc="#fff2cc", ec="#bf9000", fs=8.5)
    arrow(ax, (0.60, 0.53), (0.72, 0.53), "эксклюзивный\nдоступ", fs=7.5, offset=(0, 0.04))

    box(ax, 0.72, 0.38, 0.24, 0.30,
        "Общая таблица\n100 записей\n\nA, B = 2·A,\nC = 3·A, version",
        fc="#e2f0d9", ec="#38761d", fs=8.5)

    box(ax, 0.42, 0.82, 0.54, 0.12,
        "Журнал событий: CRITICAL_SECTION g_logCs  →  stdout\n"
        "WAIT / ACQUIRED / READ / WRITE / RELEASED / TIMEOUT / FINISHED",
        fc="#f3e5f5", ec="#7b1fa2", fs=7.8)
    arrow(ax, (0.25, 0.865), (0.42, 0.865), "logEvent()", fs=7.5, color="#7b1fa2",
          rad=0.0, offset=(0, 0.045))

    ax.text(0.5, 0.045,
            "Один мьютекс защищает всю таблицу: читатели, как и писатели, "
            "получают исключительный доступ.\n"
            "При тайм-ауте операция не выполняется и фиксируется в статистике.",
            ha="center", va="center", fontsize=8.5, bbox=dict(
                boxstyle="round,pad=0.35", fc="#fafafa", ec="#cccccc"))

    fig.tight_layout()
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    fig.savefig(FIG_DIR / "diagram_architecture.png", dpi=150)
    plt.close(fig)


def draw_states():
    fig, ax = plt.subplots(figsize=(10.0, 6.0))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    ax.set_title("Состояния участника и переходы (цикл одной операции)", fontsize=12)

    box(ax, 0.04, 0.62, 0.20, 0.14, "IDLE\n(готов к операции)", fc="#f2f2f2")
    box(ax, 0.38, 0.62, 0.22, 0.14, "WAITING\nожидание мьютекса", fc="#fff2cc")
    box(ax, 0.72, 0.80, 0.22, 0.12, "READING\n(читатель)", fc="#d9ead3")
    box(ax, 0.72, 0.46, 0.22, 0.12, "WRITING\n(писатель)", fc="#d9ead3")
    box(ax, 0.04, 0.20, 0.20, 0.12, "FINISHED\nвсе операции", fc="#eeeeee")

    # IDLE -> WAITING
    arrow(ax, (0.24, 0.69), (0.38, 0.69), "")
    ax.text(0.31, 0.79, "WAIT", ha="center", fontsize=8, color="#444444")

    # WAITING -> READING / WRITING
    arrow(ax, (0.60, 0.73), (0.72, 0.85), "")
    ax.text(0.655, 0.80, "ACQUIRED", ha="center", fontsize=8, color="#444444")
    arrow(ax, (0.60, 0.65), (0.72, 0.53), "")
    ax.text(0.655, 0.57, "ACQUIRED", ha="center", fontsize=8, color="#444444")

    # RETURN: READING -> IDLE (верхняя дуга), WRITING -> IDLE (нижняя дуга)
    arrow(ax, (0.72, 0.86), (0.14, 0.76), color="#38761d", rad=-0.40)
    ax.text(0.45, 0.98, "READ + RELEASED", ha="center", fontsize=8, color="#38761d")
    arrow(ax, (0.72, 0.46), (0.14, 0.62), color="#38761d", rad=0.40)
    ax.text(0.46, 0.33, "WRITE + RELEASED", ha="center", fontsize=8, color="#38761d")

    # TIMEOUT: WAITING -> IDLE (короткая дуга под ними)
    arrow(ax, (0.40, 0.62), (0.22, 0.62), color="#b00020", style="-|>", lw=1.2, rad=0.25)
    ax.text(0.31, 0.54, "TIMEOUT\n(операция не выполнена)", ha="center", fontsize=7.5,
            color="#b00020")

    # IDLE -> FINISHED
    arrow(ax, (0.14, 0.62), (0.14, 0.32), "")
    ax.text(0.17, 0.46, "ops исчерпаны", ha="left", fontsize=8, color="#444444")

    ax.text(0.52, 0.12,
            "Состояния WAITING/READING/WRITING/IDLE/FINISHED\n"
            "и события фиксируются в потокобезопасном журнале.",
            ha="left", va="center", fontsize=8.5, bbox=dict(
                boxstyle="round,pad=0.3", fc="#fafafa", ec="#cccccc"))
    fig.tight_layout()
    fig.savefig(FIG_DIR / "diagram_states.png", dpi=150)
    plt.close(fig)


def draw_timeline():
    if not SAMPLE_LOG.exists():
        print(f"Skip timeline: {SAMPLE_LOG} not found")
        return

    line_re = re.compile(r"^\[(\d+)\s+ms\]\s+(P\d+)\s+TID=\s*\d+\s+(\w+)")
    raw = SAMPLE_LOG.read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16", errors="replace")
    elif raw.startswith(b"\xef\xbb\xbf"):
        text = raw.decode("utf-8-sig", errors="replace")
    else:
        text = raw.decode("utf-8", errors="replace")
    events: list[tuple[int, str, str]] = []
    for line in text.splitlines():
        m = line_re.match(line)
        if m:
            events.append((int(m.group(1)), m.group(2), m.group(3)))

    intervals: dict[str, list[tuple[int, int, str]]] = {}
    waiting: dict[str, int | None] = {}
    acquired: dict[str, int | None] = {}
    labels_seen: list[str] = []
    for t, p, ev in events:
        if p not in intervals:
            intervals[p] = []
            waiting[p] = None
            acquired[p] = None
            labels_seen.append(p)
        if ev == "WAIT":
            waiting[p] = t
        elif ev == "ACQUIRED":
            if waiting[p] is not None:
                intervals[p].append((waiting[p], t, "wait"))
                waiting[p] = None
            acquired[p] = t
        elif ev == "RELEASED":
            if acquired[p] is not None:
                intervals[p].append((acquired[p], t, "work"))
                acquired[p] = None
        elif ev == "TIMEOUT":
            if waiting[p] is not None:
                intervals[p].append((waiting[p], t, "wait"))
                waiting[p] = None

    fig, ax = plt.subplots(figsize=(10.0, 4.6))
    y_positions = list(range(len(labels_seen)))
    for idx, p in enumerate(labels_seen):
        for (start, end, kind) in intervals[p]:
            color = "#f4b183" if kind == "wait" else "#70ad47"
            ax.barh(idx, max(end - start, 0.1), left=start, height=0.55,
                    color=color, edgecolor="none", alpha=0.9)
    ax.set_yticks(y_positions)
    ax.set_yticklabels(labels_seen)
    ax.invert_yaxis()
    ax.set_xlabel("Время от начала эксперимента, мс")
    ax.set_title("Временная диаграмма реального запуска: ожидание (оранжевый) и работа (зелёный)")
    ax.grid(True, axis="x", alpha=0.3)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "diagram_timeline.png", dpi=150)
    plt.close(fig)


def main():
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    draw_architecture()
    draw_states()
    draw_timeline()
    print("Diagrams saved to", FIG_DIR)


if __name__ == "__main__":
    main()
