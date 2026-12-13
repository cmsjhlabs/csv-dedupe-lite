#!/usr/bin/env python3
"""CSV Dedupe Lite (free)  -  JH Labs   [MIT License]

Two commands: dedupe and profile. CSV/TSV only. Python 3.9+, standard library only.
Want merge, join, date fixing, clean-up, split, Excel (.xlsx) support and more?
Get the full CSV & Excel Cleanup Toolkit: https://jhlabs.gumroad.com/l/smfbey
"""
import argparse, csv, io, os, re, sys
from collections import OrderedDict

__version__ = "1.0-lite"
csv.field_size_limit(min(sys.maxsize, 2 ** 31 - 1))
DELIMS = [",", ";", "\t", "|"]
FULL_URL = "https://jhlabs.gumroad.com/l/smfbey"


class ToolkitError(Exception):
    pass


def detect_encoding(raw):
    """Return (encoding, text) for bytes `raw`."""
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig", raw.decode("utf-8-sig")
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16", raw.decode("utf-16")
    for enc in ("utf-8", "cp1252"):
        try:
            return enc, raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return "latin-1", raw.decode("latin-1")


def detect_delimiter(text, hint=None):
    if hint:
        return hint
    sample = "\n".join(text.splitlines()[:50])
    if not sample.strip():
        return ","
    try:
        d = csv.Sniffer().sniff(sample, delimiters="".join(DELIMS)).delimiter
        if d in DELIMS:
            return d
    except csv.Error:
        pass
    first = sample.splitlines()[0]
    counts = {d: first.count(d) for d in DELIMS}
    best = max(counts, key=counts.get)
    return best if counts[best] else ","


def parse_delim_arg(value):
    if value is None:
        return None
    v = DELIM_NAMES.get(value.lower(), value.replace("\\t", "\t"))
    if len(v) != 1:
        raise ToolkitError("Delimiter must be one character or one of: comma, semicolon, tab, pipe.")
    return v


def read_table(path):
    if not os.path.isfile(path):
        raise ToolkitError("File not found: %s" % path)
    if path.lower().endswith((".xlsx", ".xls")):
        raise ToolkitError("Excel files need the full toolkit: " + FULL_URL + "  (or save as CSV first).")
    with open(path, "rb") as f:
        enc, text = detect_encoding(f.read())
    text = text.lstrip("\ufeff")
    delim = detect_delimiter(text)
    data = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
    headers, rows = (data[0], data[1:]) if data else ([], [])
    width = max([len(headers)] + [len(r) for r in rows])
    headers = [h if h.strip() else "column_%d" % (i + 1) for i, h in enumerate(list(headers) + [""] * (width - len(headers)))]
    rows = [list(r) + [""] * (width - len(r)) for r in rows]
    return headers, rows, delim, enc


def norm_key(v, ignore_case=False, ignore_space=False):
    v = v.strip()
    if ignore_space:
        v = re.sub(r"\s+", " ", v)
    return v.lower() if ignore_case else v


def split_list(s):
    return [p.strip() for p in s.split(",") if p.strip()] if s else []


def find_cols(headers, names, what="column"):
    """Match column names (case-insensitive, trimmed); also accept 1-based numbers like '#2'."""
    idx = []
    lowered = [h.strip().lower() for h in headers]
    for n in names:
        if n.startswith("#") and n[1:].isdigit() and 1 <= int(n[1:]) <= len(headers):
            idx.append(int(n[1:]) - 1)
        elif n.strip().lower() in lowered:
            idx.append(lowered.index(n.strip().lower()))
        else:
            raise ToolkitError("Can't find %s '%s'. Columns in this file: %s" % (what, n, ", ".join(headers)))
    return idx


def plural(n, word):
    return "%d %s%s" % (n, word, "" if n == 1 else "s")


def cmd_dedupe(args):
    headers, rows, delim, enc = read_table(args.input)
    keys = find_cols(headers, split_list(args.key)) if args.key else list(range(len(headers)))
    def k(r):
        return tuple(norm_key(r[i], args.ignore_case, args.ignore_space) for i in keys)
    if args.keep == "first":
        seen, kept = set(), []
        for r in rows:
            if k(r) not in seen:
                seen.add(k(r))
                kept.append(r)
    else:
        last = OrderedDict((k(r), n) for n, r in enumerate(rows))
        idx = set(last.values())
        kept = [r for n, r in enumerate(rows) if n in idx]
    out = args.output or "%s_deduped%s" % os.path.splitext(args.input)
    if os.path.exists(out) and os.path.samefile(out, args.input):
        raise ToolkitError("Output would overwrite the input. Choose a different -o name.")
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=delim, lineterminator="\r\n")
        w.writerow(headers)
        w.writerows(kept)
    print("Dedupe: %s read, %s removed, %s kept." % (plural(len(rows), "row"), plural(len(rows) - len(kept), "duplicate"), plural(len(kept), "row")))
    print("Saved to: %s" % out)
    print("Need merge, join, date fixing, Excel files? Full toolkit: " + FULL_URL)


def cmd_profile(args):
    headers, rows, delim, enc = read_table(args.input)
    print("Profile of %s" % os.path.basename(args.input))
    print("Rows: %d   Columns: %d   (delimiter %r, encoding %s)\n" % (len(rows), len(headers), delim, enc))
    print("%-24s %7s %7s  %s" % ("Column", "Blank", "Unique", "Sample values"))
    for i, h in enumerate(headers):
        vals = [r[i].strip() for r in rows]
        nb = [v for v in vals if v]
        samples = list(OrderedDict.fromkeys(nb))[:3]
        print("%-24s %7d %7d  %s" % (h[:24], len(vals) - len(nb), len(set(nb)), " | ".join(s[:20] for s in samples)))
    t = [tuple(r) for r in rows]
    loose = len({tuple(norm_key(v, True, True) for v in r) for r in t})
    print("\nIdentical rows: %d   Duplicates ignoring case/spaces: %d" % (len(t) - len(set(t)), len(t) - loose))
    print("More checks (per-column duplicate hints, Excel support) in the full toolkit: " + FULL_URL)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="csv_dedupe_lite.py", description="Free CSV Dedupe Lite by JH Labs. Full toolkit: " + FULL_URL)
    sub = ap.add_subparsers(dest="command", metavar="command")
    sub.required = True
    p = sub.add_parser("dedupe", help="Remove duplicate rows.")
    p.add_argument("input")
    p.add_argument("--key", help="Column(s) that define a duplicate, comma separated. Default: whole row.")
    p.add_argument("--keep", choices=["first", "last"], default="first")
    p.add_argument("-i", "--ignore-case", action="store_true")
    p.add_argument("-s", "--ignore-space", action="store_true")
    p.add_argument("-o", "--output", help="Output file (default: <input>_deduped.csv). The original is never changed.")
    p.set_defaults(func=cmd_dedupe)
    p = sub.add_parser("profile", help="Quick health report on a file.")
    p.add_argument("input")
    p.set_defaults(func=cmd_profile)
    args = ap.parse_args(argv)
    try:
        args.func(args)
    except ToolkitError as e:
        print("Error: %s" % e, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
