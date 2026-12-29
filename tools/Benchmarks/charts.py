"""Render the three documentation charts from the raw run medians."""
import csv
import math
import statistics
import subprocess
from pathlib import Path

ink, muted = "#142E40", "#455F71"
green, blue, gold = "#047664", "#315DA7", "#AB5519"
paper, grid = "#F6F9FB", "#DBE5EC"
samples = {}
with open("measurements.csv", newline="") as source:
    for row in csv.DictReader(source):
        key = (row["operation"], row["kind"], int(row["rows"]), int(row["columns"]))
        samples.setdefault(key, []).append((float(row["ms"]), int(row["peak_rss_bytes"]) / 2**20))


def median(op, kind="numbers", rows=100000, columns=10, metric=0):
    values = samples[op, kind, rows, columns]
    if len(values) != 3:
        raise ValueError("Expected three trials per workload")
    return statistics.median(pair[metric] for pair in values)


def rect(x, y, w, h, color, radius=0):
    svg.append(f'<rect x="{x}" y="{y}" rx="{radius}" width="{w}" height="{h}" fill="{color}"/>')


def label(x, y, text, size=17, color=ink, bold=False, anchor="start"):
    weight = "700" if bold else "400"
    svg.append(f'<text x="{x}" y="{y}" font-size="{size}" font-weight="{weight}" '
               f'text-anchor="{anchor}" fill="{color}">{text}</text>')


def start(title, subtitle, height):
    svg.clear()
    svg.append(f'<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="{height * 2}" '
               f'viewBox="0 0 960 {height}" font-family="DejaVu Sans">')
    rect(0, 0, 960, height, paper)
    rect(0, 0, 8, height, green)
    label(36, 43, title, 26, bold=True)
    label(36, 73, subtitle, 16, muted)


def save(name):
    svg.append("</svg>")
    Path("images").mkdir(exist_ok=True)
    subprocess.run(["rsvg-convert", "-o", f"images/{name}.png"], input="".join(svg).encode(), check=True)


svg = []
kinds = [("numbers", "Integers"), ("shared", "Repeated text"), ("inline", "Unique text")]
start("One million cells in JumboExcel", "100,000 rows × 10 columns   /   Median elapsed time in milliseconds   /   Lower is faster", 356)
ops = [("write", "Write", green), ("read", "Read", blue), ("copy", "Copy", gold)]
scale = 151 / max(median(op, k) for op, _, _ in ops for k, _ in kinds)
for i, (_, title) in enumerate(kinds):
    label(36, 173 + i * 54, title, 17, bold=True)
for j, (op, title, color) in enumerate(ops):
    x = 210 + j * 245
    label(x, 122, title, 18, color, True)
    for i, (kind, _) in enumerate(kinds):
        y = 156 + i * 54
        value = median(op, kind)
        rect(x, y, 151, 22, grid, 4)
        rect(x, y, value * scale, 22, color, 4)
        label(x + 218, y + 17, f"{value:,.0f}", 17, ink, True, "end")
label(36, 331, "JumboExcel 1.2.0-alpha.1    /    .NET 10    /    Linux ARM64    /    Three runs per case", 15, muted)
save("throughput")

start("Reading one million integers", "The same XLSX file, fully enumerated and summed   /   Lower is better", 302)
for i, title in enumerate(["JumboExcel", "NPOI XSSFWorkbook"]):
    label(36, 174 + i * 55, title, 17, ink, True)
for j, (title, unit) in enumerate([("Elapsed time", "ms"), ("Peak process RSS", "MiB")]):
    x = 260 + j * 345
    label(x, 122, title, 18, ink, True)
    values = [median(op, metric=j) for op in ["read", "npoi"]]
    for i, value in enumerate(values):
        y = 155 + i * 55
        rect(x, y, 204, 24, grid, 4)
        rect(x, y, value / max(values) * 204, 24, [green, blue][i], 4)
        label(x + 309, y + 19, f"{value:,.0f} {unit}", 17, ink, True, "end")
label(36, 277, "JumboExcel 1.2.0-alpha.1    /    NPOI 2.7.7    /    .NET 10    /    Median of three runs", 15, muted)
save("memory")

start("How worksheet size affects write time", "Sequential integers   /   Median elapsed time in milliseconds   /   Darker cells take longer", 395)
label(36, 120, "Rows", 17, muted, True)
columns = [5, 10, 20, 40]
rows = [1000, 10000, 50000, 100000]
high = max(median("write", rows=r, columns=c) for r in rows for c in columns)
for j, c in enumerate(columns):
    label(253 + j * 190, 120, f"{c} columns", 17, muted, True, "middle")
for i, r in enumerate(rows):
    y = 137 + i * 53
    label(36, y + 31, f"{r:,}", 17, ink, True)
    for j, c in enumerate(columns):
        value = median("write", rows=r, columns=c)
        weight = math.sqrt(value / high)
        color = "#" + "".join(f"{round(a + (b-a)*weight):02x}" for a, b in zip((233, 247, 244), (1, 83, 76)))
        rect(161 + j * 190, y, 184, 47, color, 5)
        label(253 + j * 190, y + 31, f"{value:,.1f}", 18, "white" if weight > 0.60 else "#06272B", True, "middle")
label(36, 375, "JumboExcel 1.2.0-alpha.1    /    .NET 10    /    Linux ARM64    /    Three runs per case", 15, muted)
save("heatmap")
