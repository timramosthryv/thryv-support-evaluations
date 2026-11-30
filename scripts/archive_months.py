"""Keep one permanent file per month of QA evaluations in data/.

Every weekly upload replaces evals.csv, so any month that is not in the newest export
drops out of the dashboards. This script walks every saved version of evals.csv and,
for each month from ARCHIVE_FROM on, keeps the fullest export of that month as
data/evals-YYYY-MM.csv. A later export wins when it has at least as many rows for
that month. A smaller, partial export never replaces a fuller one, and nothing is
ever deleted.

The rows of one month always come from a single export. Exports taken on either side
of a daylight-saving change can show the same evaluation an hour apart, so mixing
exports would double count.

Both dashboards already read every file in data/ and merge it with evals.csv.
"""

import csv
import io
import os
import re
import subprocess
import sys
import warnings
from datetime import date, datetime

warnings.filterwarnings("ignore", message="Workbook contains no default style")

SOURCE = "evals.csv"
OUT_DIR = "data"
ARCHIVE_FROM = os.environ.get("ARCHIVE_FROM", "2026-10")  # earlier months are covered by the frozen archive


def git(*args):
    return subprocess.check_output(["git", *args])


def cell(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def read_rows(raw):
    """Return header + rows from an 8x8 export (Excel saved as evals.csv, or real CSV)."""
    if raw[:2] == b"PK":
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        rows = [[cell(c) for c in r] for r in wb.worksheets[0].iter_rows(values_only=True)]
    else:
        text = raw.decode("utf-8-sig", errors="replace").replace("\r\n", "\n").replace("\r", "\n")
        rows = [[cell(c) for c in r] for r in csv.reader(io.StringIO(text))]
    for i, r in enumerate(rows[:12]):
        low = [c.lower() for c in r]
        if "evaluation date" in low and any("agent name" in c for c in low):
            header = r
            while header and header[-1] == "":
                header = header[:-1]
            body = [(r + [""] * len(header))[: len(header)] for r in rows[i + 1 :] if any(c != "" for c in r)]
            return header, body
    return None, []


def month_of(value):
    m = re.match(r"(\d{4})-(\d{2})", value)
    if m:
        return f"{m.group(1)}-{m.group(2)}"
    m = re.match(r"(\d{1,2})/\d{1,2}/(\d{4})", value)
    if m:
        return f"{m.group(2)}-{int(m.group(1)):02d}"
    return None


def split_by_month(header, body):
    e = [c.lower() for c in header].index("evaluation date")
    out = {}
    for r in body:
        m = month_of(r[e])
        if m and m >= ARCHIVE_FROM:
            out.setdefault(m, []).append(r)
    return out


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    best = {}  # month -> (row count, header, rows, source label)

    # Files already in data/ are candidates too, so a fuller file added by hand is never overwritten.
    for name in sorted(os.listdir(OUT_DIR)):
        m = re.fullmatch(r"evals-(\d{4}-\d{2})\.csv", name)
        if m:
            with open(os.path.join(OUT_DIR, name), "rb") as f:
                header, body = read_rows(f.read())
            if header:
                best[m.group(1)] = (len(body), header, body, "existing " + name)

    shas = git("log", "--reverse", "--format=%H", "--", SOURCE).decode().split()
    for sha in shas:
        try:
            header, body = read_rows(git("show", f"{sha}:{SOURCE}"))
        except Exception as exc:  # a damaged or empty version should not stop the run
            print(f"skip {sha[:7]}: {exc}", file=sys.stderr)
            continue
        if not header:
            continue
        for m, rows in split_by_month(header, body).items():
            if m not in best or len(rows) >= best[m][0]:
                best[m] = (len(rows), header, rows, sha[:7])

    for m, (n, header, rows, src) in sorted(best.items()):
        path = os.path.join(OUT_DIR, f"evals-{m}.csv")
        buf = io.StringIO()
        csv.writer(buf, lineterminator="\n").writerows([header, *rows])
        new = buf.getvalue()
        old = open(path, encoding="utf-8").read() if os.path.exists(path) else None
        if new != old:
            with open(path, "w", encoding="utf-8", newline="") as f:
                f.write(new)
            print(f"{path}: {n} evaluations (from {src})")
        else:
            print(f"{path}: unchanged, {n} evaluations")


if __name__ == "__main__":
    main()
