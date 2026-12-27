"""Turns the result.json files of install-timing.yml into Markdown tables."""

import json
import pathlib
import random
import statistics as st
import sys

METHODS = ["choco", "odt-latest", "odt-pinned"]
RESAMPLES = 20000

runs = [
    json.loads(p.read_text(encoding="utf-8-sig"))
    for p in pathlib.Path(sys.argv[1]).rglob("result.json")
]
by = {m: sorted((r for r in runs if r["method"] == m), key=lambda r: r["rep"]) for m in METHODS}
seconds = {m: [r["seconds"] for r in by[m]] for m in METHODS}

print("## Install time\n")
print("| Method | Runs | Median | Mean | Min | Max | Median received |")
print("| --- | --: | --: | --: | --: | --: | --: |")
for m in METHODS:
    s = seconds[m]
    if s:
        mb = st.median(r["receivedMB"] for r in by[m])
        print(f"| {m} | {len(s)} | {st.median(s):.0f} s | {st.mean(s):.0f} s | {min(s):.0f} s | {max(s):.0f} s | {mb:.0f} MB |")

random.seed(0)
print("\n## Time saved compared with choco\n")
print("| Method | Difference of medians | 95% bootstrap interval | Permutation p (means, two-sided) |")
print("| --- | --: | --: | --: |")
for m in METHODS[1:]:
    a, b = seconds["choco"], seconds[m]
    if not a or not b:
        continue
    boot = sorted(
        st.median(random.choices(a, k=len(a))) - st.median(random.choices(b, k=len(b)))
        for _ in range(RESAMPLES)
    )
    low, high = boot[int(0.025 * RESAMPLES)], boot[int(0.975 * RESAMPLES)]
    observed = abs(st.mean(a) - st.mean(b))
    pool, hits = a + b, 0
    for _ in range(RESAMPLES):
        random.shuffle(pool)
        hits += abs(st.mean(pool[: len(a)]) - st.mean(pool[len(a):])) >= observed - 1e-9
    p = (hits + 1) / (RESAMPLES + 1)
    print(f"| {m} | {st.median(a) - st.median(b):.0f} s | {low:.0f} to {high:.0f} s | {p:.4f} |")

print("\n## Median time per phase\n")
print("| Method | Before setup.exe | setup.exe /download | setup.exe /configure |")
print("| --- | --: | --: | --: |")
for m in METHODS:
    phases = []
    for r in by[m]:
        k = r["marks"]
        if "configure" not in k or (m == "choco" and "download" not in k):
            continue
        first = k.get("download", k["configure"])
        phases.append((first, k["configure"] - first, r["seconds"] - k["configure"]))
    if phases:
        before, download, configure = (st.median(x) for x in zip(*phases))
        print(f"| {m} | {before:.0f} s | {f'{download:.0f} s' if m == 'choco' else '-'} | {configure:.0f} s |")

print("\n## Median by CPU\n")
print("Runners do not all have the same CPU, which could favour a method by chance.\n")
print("| CPU | " + " | ".join(METHODS) + " |")
print("| --- |" + " --: |" * len(METHODS))
for cpu in sorted({r["cpu"].strip() for r in runs}):
    cells = []
    for m in METHODS:
        s = [r["seconds"] for r in by[m] if r["cpu"].strip() == cpu]
        cells.append(f"{st.median(s):.0f} s (n={len(s)})" if s else "-")
    print(f"| {cpu} | " + " | ".join(cells) + " |")

print("\n## Every run\n")
print("| Method | Rep | Seconds | Received | Office | Image | CPU |")
print("| --- | --: | --: | --: | --- | --- | --- |")
for m in METHODS:
    for r in by[m]:
        print(f"| {m} | {r['rep']} | {r['seconds']} | {r['receivedMB']} MB | {r['office']} | {r['image']} | {r['cpu']} |")
