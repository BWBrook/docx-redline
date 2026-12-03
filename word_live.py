# /// script
# requires-python = ">=3.10"
# ///
"""Apply the same ops.json to a document open in Microsoft Word for Mac, live.

Use this when the document lives online (SharePoint or OneDrive) and must be
edited in place, not replaced by a file. Word records every change as a tracked
change and attributes it to whoever is signed in to Word.

    uv run word_live.py --list                         # documents open in Word
    uv run word_live.py "DOC NAME.docx" --dump > word.txt
    uv run word_live.py "DOC NAME.docx" ops.json --dry-run
    uv run word_live.py "DOC NAME.docx" ops.json

Contexts are matched against Word's own text, which includes text already
marked as deleted. Build them from --dump, not from an accepted view.

Every op is located in one snapshot and must match exactly once; no two may
overlap. Ops are then applied from the end of the document backwards so earlier
positions stay valid. Before each write the target is read back and must equal
the expected text, and a replacement may not touch an existing tracked change.
The run stops at the first failure. Track Changes must already be on.
"""

import argparse
import json
import subprocess
import sys
from pathlib import Path

SCRIPT = r'''
on run argv
	set mode to item 1 of argv
	tell application "Microsoft Word"
		if mode is "list" then
			set out to ""
			repeat with i from 1 to (count of documents)
				set out to out & (name of document i) & tab & (full name of document i) & linefeed
			end repeat
			return out
		end if
		set d to document (item 2 of argv)
		if mode is "text" then return content of text object of d
		if mode is "state" then return ((track revisions of d) as text) & tab & (count of Word comments of d) & tab & (count of revisions of d) & tab & (full name of d)
		if (track revisions of d) is not true then return "ERR Track Changes is off"
		set s to (item 3 of argv) as integer
		set e to (item 4 of argv) as integer
		set expected to item 5 of argv
		set r to create range d start s end e
		set got to content of r
		if s < e and got is not expected then return "ERR target reads [" & got & "]"
		if mode is "replace" then
			if s < e then
				try
					set revs to revisions of r
				on error msg
					return "ERR cannot check for existing tracked changes: " & msg
				end try
				if revs is not missing value and (length of revs) > 0 then return "ERR target holds an existing tracked change"
			end if
			set newText to item 6 of argv
			if s = e then
				insert text newText at r
			else
				set content of r to newText
			end if
			return "OK"
		end if
		if mode is "comment" then
			make new Word comment at d with properties {scope:r, comment text:(item 6 of argv)}
			return "OK"
		end if
	end tell
	return "ERR unknown mode"
end run
'''


def word(*args):
    r = subprocess.run(["osascript", "-", *args], input=SCRIPT, capture_output=True, text=True)
    if r.returncode:
        raise RuntimeError(r.stderr.strip())
    return r.stdout.rstrip("\n")


def u16(text, k):
    return len(text[:k].encode("utf-16-le")) // 2


def plan(text, ops):
    out, problems = [], []
    for i, op in enumerate(ops):
        target = op.get("old", op.get("t", ""))
        before, needle = op.get("b", ""), op.get("b", "") + target + op.get("a", "")
        hits, k = [], text.find(needle)
        while k != -1:
            hits.append(k)
            k = text.find(needle, k + 1)
        if len(hits) != 1:
            problems.append(f"op {i}: {len(hits)} matches for {needle!r}")
            continue
        s = hits[0] + len(before)
        out.append({"i": i, "s": s, "e": s + len(target), "target": target, **op})
    spans = sorted(out, key=lambda p: (p["s"], p["e"]))
    for a, b in zip(spans, spans[1:]):
        if b["s"] < a["e"] or a["s"] == b["s"]:
            problems.append(f"ops {a['i']} and {b['i']} overlap")
    return sorted(out, key=lambda p: -p["s"]), problems


def expected_text(text, steps):
    for p in steps:
        if p["op"] == "rep" and p["new"]:
            text = text[: p["s"]] + p["new"] + text[p["s"]:]
    return text


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("document", nargs="?", help="document name as shown by --list")
    ap.add_argument("ops", nargs="?")
    ap.add_argument("--list", action="store_true", help="list documents open in Word")
    ap.add_argument("--dump", action="store_true", help="print Word's text for the document")
    ap.add_argument("--dry-run", action="store_true", help="locate every op but change nothing")
    args = ap.parse_args()

    if args.list:
        print(word("list"))
        return
    if not args.document:
        ap.error("DOCUMENT is required")
    text = word("text", args.document)
    if args.dump:
        print(text)
        return
    if not args.ops:
        ap.error("OPS is required unless --dump or --list")

    tracking, comments0, _, full = word("state", args.document).split("\t")
    print(f"{args.document}: {full}")
    if tracking != "true":
        sys.exit("Track Changes is off in this document; turn it on in Word first.")
    steps, problems = plan(text, json.loads(Path(args.ops).read_text()))
    for msg in problems:
        print(msg, file=sys.stderr)
    if problems:
        sys.exit(f"{len(problems)} problem(s); nothing changed")
    print(f"{len(steps)} ops located")
    if args.dry_run:
        return

    for n, p in enumerate(steps, 1):
        s, e = u16(text, p["s"]), u16(text, p["e"])
        if p["op"] == "rep":
            out = word("replace", args.document, str(s), str(e), p["target"], p["new"])
        else:
            out = word("comment", args.document, str(s), str(e), p["target"], p["c"])
        if out != "OK":
            sys.exit(f"stopped at op {p['i']} ({n - 1} of {len(steps)} applied): {out}")

    after = word("text", args.document)
    comments1 = int(word("state", args.document).split("\t")[1])
    n_com = sum(p["op"] == "com" for p in steps)
    text_ok = after == expected_text(text, steps)
    com_ok = comments1 == int(comments0) + n_com
    print(f"applied {len(steps)}; text check {'passed' if text_ok else 'FAILED'}; "
          f"comments {comments0} -> {comments1} {'(as expected)' if com_ok else '(UNEXPECTED)'}")
    if not (text_ok and com_ok):
        sys.exit(1)


if __name__ == "__main__":
    main()
