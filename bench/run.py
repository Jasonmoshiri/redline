"""The redline benchmark.

    python bench/run.py                     # generate, apply, check, plant; write docs/results.md
    pwsh bench/word_check.ps1 -Dir bench/out/cases -Compare     # optional, Windows with Word
    python bench/run.py --reuse             # same, with Word's results folded in

Every document, edit and mistake is made up and generated from the seed.
"""
from __future__ import annotations

import argparse
import io
import json
import random
import statistics
import sys
import time
import zipfile
import zlib
from collections import Counter, defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "src"))
sys.path.insert(0, str(HERE))

import docgen  # noqa: E402
import edits as E  # noqa: E402
import plants as P  # noqa: E402
from redline import views  # noqa: E402
from redline.apply import apply_edits  # noqa: E402
from redline.ooxml import Package  # noqa: E402
from redline.verify import verify  # noqa: E402

AUTHOR, DATE = "AI reviewer", "2026-12-14T09:00:00Z"
STORY_PARTS = {"word/document.xml", "word/header1.xml", "word/footer1.xml", "word/footnotes.xml"}


def contents(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return {n: zf.read(n) for n in zf.namelist()}


def first_difference(want: list[str], got: list[str]) -> str:
    for k, (a, b) in enumerate(zip(want, got)):
        if a != b:
            return f"paragraph {k + 1}: expected {a!r}, got {b!r}"
    return f"expected {len(want)} paragraphs, got {len(got)}"


def run_case(seed: int, cases: Path, reuse: bool) -> dict:
    prior = seed % 2 == 0
    model = docgen.build(seed, prior)
    rng = random.Random(seed * 31 + 7)
    batch, _ = E.batch(model, rng, size=rng.randint(4, 7))
    want = E.expected(model, batch)
    folder = cases / f"{seed:04d}"
    if reuse and (folder / "redline.docx").exists():
        original = (folder / "original.docx").read_bytes()
        redline = (folder / "redline.docx").read_bytes()
        result, ms = None, None
    else:
        original = docgen.write(model)
        pkg = Package(original)
        t0 = time.perf_counter()
        result = apply_edits(pkg, {"author": AUTHOR, "edits": [e.spec for e in batch]}, date=DATE)
        redline = pkg.save()
        ms = (time.perf_counter() - t0) * 1000
    problems: list[str] = []
    if result is not None:
        if result.refused:
            problems.append(f"refused: {result.refused}")
        if result.intended != want:
            for key in want:
                if result.intended.get(key) != want[key]:
                    problems.append(f"engine's intended text, {key}: {first_difference(want[key], result.intended.get(key, []))}")
    rv = Package(redline)
    accepted, rejected = views.texts(rv, views.accept_all), views.texts(rv, views.reject_all)
    for key, lines in want.items():
        if accepted.get(key) != lines:
            problems.append(f"accept all, {key}: {first_difference(lines, accepted.get(key, []))}")
    for key, lines in model.rejected().items():
        if rejected.get(key) != lines:
            problems.append(f"reject all, {key}: {first_difference(lines, rejected.get(key, []))}")
    report = verify(Package(original), rv, want)
    problems += [f"verify: {f.kind}: {f.message}" for f in report.findings]
    a, b = contents(original), contents(redline)
    edited = {"word/document.xml"} | ({"word/header1.xml"} if any(e.kind == "header" for e in batch) else set()) \
        | ({"word/footnotes.xml"} if any(e.kind == "footnote" for e in batch) else set())
    for name in sorted(set(a) | set(b)):
        if name not in edited and a.get(name) != b.get(name):
            problems.append(f"{name} changed although no edit touched it")
    folder.mkdir(parents=True, exist_ok=True)
    if not reuse or not (folder / "redline.docx").exists():
        (folder / "original.docx").write_bytes(original)
        (folder / "redline.docx").write_bytes(redline)
    (folder / "case.json").write_text(json.dumps({
        "seed": seed, "earlier_changes": prior, "author": AUTHOR, "date": DATE,
        "edits": [{"kind": e.kind, **e.spec} for e in batch], "expected": want, "rejected": model.rejected(),
        "problems": problems}, ensure_ascii=False, indent=1), encoding="utf-8")
    return {"seed": seed, "prior": prior, "kinds": [e.kind for e in batch], "ok": not problems, "problems": problems,
            "ms": ms, "revisions": sum(sum(c.values()) for c in report.new_changes.values()),
            "original": original, "redline": redline, "want": want, "model": model}


def run_refusal(seed: int, model, original: bytes) -> dict | None:
    kind = E.REFUSED[seed % len(E.REFUSED)]
    edit = E.refusal(model, random.Random(seed * 13 + 5), kind)
    if edit is None:
        return None
    pkg = Package(original)
    result = apply_edits(pkg, {"author": AUTHOR, "edits": [edit.spec]}, date=DATE)
    after = contents(pkg.save())
    unchanged = after == contents(original)
    reasons = [r["reason"] for r in result.refused]
    ok = len(reasons) == 1 and edit.expect in reasons[0] and not result.changed and unchanged
    return {"kind": kind, "ok": ok, "reason": reasons[0] if reasons else "(applied)", "unchanged": unchanged}


def run_plants(original: bytes, redline: bytes, want, seed: int, author: str, date: str) -> list[dict]:
    out = []
    for name, (plant, kind, needs_intended) in P.PLANTS.items():
        pkg = Package(redline)
        what = plant(pkg, random.Random(zlib.crc32(f"{seed}:{name}".encode())), {"author": author, "date": date})
        if what is None:
            continue
        planted = pkg.save()
        if contents(planted) == contents(redline):
            continue
        report = verify(Package(original), Package(planted), want if needs_intended else None)
        kinds = sorted({f.kind for f in report.findings})
        out.append({"plant": name, "caught": kind in kinds, "kinds": kinds, "what": what})
    return out


WORD_STORIES = {"1": "body", "2": "footnotes", "7": "header (section 1)", "9": "footer (section 1)"}


def word_lines(text: str, story: str) -> list[str]:
    # \x07 ends a table cell. Word's story text usually puts \r before it, but not always (a reopened file with no
    # revisions at all gave "Service\x07Monthly fee\r\x07"), so a cell end counts as a paragraph end by itself.
    text = text.replace("\x07", "\r").replace("\x0b", "\n").replace("\x0c", "\n").replace("\x0e", "\n")
    text = text.replace("\x1e", "‑").replace("\x1f", "­").replace("\x05", "")
    text = text.replace("\x02", views.OBJECT if story == "body" else "").replace("\x01", views.OBJECT)
    return [line for line in text.split("\r") if line.strip()]


def ours(lines_by_story: dict[str, list[str]], story: str) -> list[str]:
    if story == "footnotes":
        keys = sorted((k for k in lines_by_story if k.startswith("footnote ")), key=lambda k: int(k.split()[1]))
        lines = [x for k in keys for x in lines_by_story[k]]
    else:
        lines = lines_by_story.get(story, [])
    return [x for x in lines if x.strip()]


def word_differences(stories: dict | None, expected: dict[str, list[str]], view: str) -> list[str]:
    """Where Word's text for a view differs from the expected text, story by story."""
    notes = []
    for code, story in WORD_STORIES.items():
        got = word_lines((stories or {}).get(code, ""), story)
        want = ours(expected, story)
        if got != want:
            notes.append(f"{view} {story}: {first_difference(want, got)}")
    return notes


def word_results(case: dict, folder: Path) -> dict | None:
    path = folder / "word.json"
    if not path.exists():
        return None
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    out = {"opened": data["opened"], "error": data["error"], "reject": True, "accept": True, "notes": []}
    if not data["opened"]:
        out["reject"] = out["accept"] = False
        return out
    for view, expected in (("reject", case["model"].rejected()), ("accept", case["want"])):
        notes = word_differences(data[view], expected, view)
        out[view] = not notes
        out["notes"] += notes
    compare = folder / "word-compare.docx"
    if compare.exists() and data.get("compare"):
        # Word's Compare diffs the accepted text, so its redline's Reject All should give the draft with any
        # earlier changes accepted, and its Accept All the intended text. Where Word's own reading of its
        # redline says otherwise, the redline itself is wrong, and a verify finding there is a real catch.
        cw = data["compare"]
        base = case["model"].accepted() if case["prior"] else case["model"].rejected()
        out["compare_word"] = word_differences(cw["reject"], base, "reject") + word_differences(cw["accept"], case["want"], "accept")
        out["compare_authors"] = cw.get("authors") or []
        report = verify(Package(case["original"]), Package.open(compare), case["want"])
        out["compare_findings"] = [f"{f.kind}: {f.message}" for f in report.findings]
        out["compare_kinds"] = sorted({f.kind for f in report.findings})
        out["compare_bytes"] = compare.read_bytes()
    return out


def compare_verdict(w: dict, prior: bool) -> str:
    """How verify did on one of Word's redlines, refereed by Word's own reading of it."""
    kinds = [k for k in w["compare_kinds"] if not (prior and k == "prior-change")]
    if prior and "prior-change" not in w["compare_kinds"]:
        return "missed"  # the earlier reviewer's marks are gone and verify said nothing
    if w["compare_word"]:
        return "caught" if kinds else "missed"
    return "false alarm" if kinds else "clean"


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--docs", type=int, default=150)
    ap.add_argument("--seed", type=int, default=2026)
    ap.add_argument("--out", default=str(HERE / "out"))
    ap.add_argument("--results", default=str(HERE.parent / "docs" / "results.md"))
    ap.add_argument("--reuse", action="store_true", help="use the files already in --out (after word_check.ps1)")
    ap.add_argument("--no-plants", action="store_true")
    args = ap.parse_args(argv)
    cases_dir = Path(args.out) / "cases"
    seeds = [args.seed * 1000 + k for k in range(args.docs)]
    t0 = time.perf_counter()
    cases, refusals, plants, word = [], [], [], {}
    word_plants = []
    for seed in seeds:
        case = run_case(seed, cases_dir, args.reuse)
        cases.append(case)
        r = run_refusal(seed, case["model"], case["original"])
        if r:
            refusals.append(r)
        if not args.no_plants and case["ok"]:
            for p in run_plants(case["original"], case["redline"], case["want"], seed, AUTHOR, DATE):
                plants.append(p)
        w = word_results(case, cases_dir / f"{seed:04d}")
        if w:
            word[seed] = w
            # plant mistakes only into Word redlines that are right by Word's own reading and verify passes
            if not case["prior"] and "compare_bytes" in w and not args.no_plants and compare_verdict(w, False) == "clean":
                for p in run_plants(case["original"], w["compare_bytes"], case["want"], seed, "Word Compare", DATE):
                    word_plants.append(p)
    seconds = time.perf_counter() - t0

    ok = [c for c in cases if c["ok"]]
    edits = Counter(k for c in cases for k in c["kinds"])
    edits_ok = Counter(k for c in ok for k in c["kinds"])
    print(f"batches: {len(ok)}/{len(cases)} clean; edits {sum(edits_ok.values())}/{sum(edits.values())}")
    for c in cases:
        if not c["ok"]:
            print(f"  seed {c['seed']} ({', '.join(c['kinds'])}):")
            for p in c["problems"][:6]:
                print(f"     {p}")
    print(f"refusals: {sum(r['ok'] for r in refusals)}/{len(refusals)}")
    for r in refusals:
        if not r["ok"]:
            print(f"  {r['kind']}: {r['reason']} (unchanged {r['unchanged']})")
    by_plant = defaultdict(list)
    for p in plants:
        by_plant[p["plant"]].append(p)
    print(f"plants: {sum(p['caught'] for p in plants)}/{len(plants)} caught")
    for name, items in by_plant.items():
        missed = [p for p in items if not p["caught"]]
        if missed:
            print(f"  {name}: {len(items) - len(missed)}/{len(items)}; e.g. {missed[0]['what']} -> {missed[0]['kinds']}")
    if word:
        bad = {s: w for s, w in word.items() if not (w["opened"] and w["reject"] and w["accept"])}
        print(f"word: {len(word) - len(bad)}/{len(word)} agree")
        for s, w in list(bad.items())[:5]:
            print(f"  seed {s}: {w['error'] or w['notes'][:3]}")
        verdicts = {s: compare_verdict(w, cases[seeds.index(s)]["prior"]) for s, w in word.items() if "compare_kinds" in w}
        print(f"verify on Word's own redlines: {dict(Counter(verdicts.values()))}")
        for s, v in verdicts.items():
            if v != "clean":
                w = word[s]
                print(f"  seed {s} [{v}] prior={cases[seeds.index(s)]['prior']} authors={w['compare_authors']}")
                print(f"     word: {w['compare_word'][:2]}")
                print(f"     verify: {w['compare_findings'][:3]}")
    write_results(Path(args.results), args, cases, refusals, plants, word, word_plants, seconds)
    return 0 if len(ok) == len(cases) and all(r["ok"] for r in refusals) else 1


def write_results(path: Path, args, cases, refusals, plants, word, word_plants, seconds) -> None:
    ok = [c for c in cases if c["ok"]]
    n_prior = sum(c["prior"] for c in cases)
    edits = Counter(k for c in cases for k in c["kinds"])
    edits_ok = Counter(k for c in ok for k in c["kinds"])
    times = [c["ms"] for c in cases if c["ms"] is not None]
    lines = [
        "# Results",
        "",
        f"Generated by `python bench/run.py --docs {args.docs} --seed {args.seed}`"
        + (" and `pwsh bench/word_check.ps1`, then `--reuse`." if word else "."),
        f"Every document, name, clause and edit is made up. {len(cases)} service agreements, {n_prior} of them already carrying",
        "a counterparty's tracked changes (insertions, deletions, a formatting change, a whole new paragraph and a deleted one).",
        "",
        "## Applying edits",
        "",
        "A batch passes only if all of these hold:",
        "- every edit was applied, none refused;",
        "- accepting all changes gives the expected text in every story, worked out by the generator with plain string edits;",
        "- rejecting all changes gives back the original text in every story;",
        "- `verify` (original, redline, expected) reports nothing at all;",
        "- every part of the file that no edit touched is byte-for-byte the same.",
        "",
        f"**{len(ok)} of {len(cases)} batches passed, {sum(edits_ok.values())} of {sum(edits.values())} edits.**"
        + (f" Median time per batch: {statistics.median(times):.0f} ms." if times else ""),
        "",
        "| Edit | Edits | In passing batches |",
        "|---|---:|---:|",
    ]
    for kind in E.POSITIVE:
        if edits[kind]:
            lines.append(f"| {kind} | {edits[kind]} | {edits_ok[kind]} |")
    failed = [c for c in cases if not c["ok"]]
    if failed:
        lines += ["", "Failed batches:", ""]
        for c in failed:
            lines.append(f"- seed {c['seed']}: " + "; ".join(c["problems"][:3]))
    lines += ["", "## Refusing what it can't do safely", "",
              "Each of these is a one-edit batch that must be refused with the right reason and leave the file unchanged.", "",
              "| Edit | Cases | Refused correctly |", "|---|---:|---:|"]
    rc, rok = Counter(r["kind"] for r in refusals), Counter(r["kind"] for r in refusals if r["ok"])
    for kind in E.REFUSED:
        if rc[kind]:
            example = next(r["reason"] for r in refusals if r["kind"] == kind)
            lines.append(f"| {kind} | {rc[kind]} | {rok[kind]} |")
    lines += ["", "Example reasons:", ""]
    for kind in E.REFUSED:
        example = next((r["reason"] for r in refusals if r["kind"] == kind), None)
        if example:
            lines.append(f"- {kind}: “{example}”")

    lines += ["", "## Microsoft Word as referee", ""]
    if word:
        opened = sum(w["opened"] for w in word.values())
        rej = sum(w["reject"] for w in word.values())
        acc = sum(w["accept"] for w in word.values())
        lines += [
            "`bench/word_check.ps1` opened every redline in Word 16 on Windows, ran Word's own Reject All and Accept All story by",
            "story, and compared the text of the body, footnotes, header and footer with the generator's expected text.",
            "",
            "| Check | Agreed |", "|---|---:|",
            f"| Word opened the file without an error | {opened} of {len(word)} |",
            f"| Word's Reject All gives the original | {rej} of {len(word)} |",
            f"| Word's Accept All gives the intended text | {acc} of {len(word)} |",
        ]
        bad = [(s, w) for s, w in word.items() if not (w["opened"] and w["reject"] and w["accept"])]
        for s, w in bad[:10]:
            lines.append(f"\n- seed {s}: {w['error'] or '; '.join(w['notes'][:2])}")
        prior_of = {c["seed"]: c["prior"] for c in cases}
        kinds_of = {c["seed"]: c["kinds"] for c in cases}
        made = {s: w for s, w in word.items() if "compare_kinds" in w}
        right = {s: w for s, w in made.items() if not w["compare_word"]}
        wrong = {s: w for s, w in made.items() if w["compare_word"]}
        quiet = sum(1 for s, w in right.items() if not [k for k in w["compare_kinds"] if not (prior_of[s] and k == "prior-change")])
        caught = sum(bool([k for k in w["compare_kinds"] if k != "prior-change"]) for w in wrong.values())
        dropped = {s: w for s, w in made.items() if prior_of[s] and "Counterparty Counsel" not in w["compare_authors"]}
        flagged = sum("prior-change" in w["compare_kinds"] for w in dropped.values())
        cc = [s for s in wrong if "content control" in kinds_of[s]]
        lines += [
            "", "### `verify` on redlines that Word made", "",
            "Word accepted each redline, saved the result, and ran its own Compare of the original against it: a redline that",
            "redline didn't write, in Word's own XML. Then Word itself ran Reject All and Accept All on that redline, story by",
            "story. Word's own reading is the referee: if its Reject All gives back the draft and its Accept All the intended",
            "text, Word's redline is right, and any `verify` finding on it would be a false alarm.", "",
            "| Word's redline, by Word's own reading | Drafts | `verify` |", "|---|---:|---|",
            f"| right | {len(right)} | reported nothing on {quiet} of {len(right)} |",
            f"| wrong: Reject All doesn't give back the draft | {len(wrong)} | flagged {caught} of {len(wrong)} |",
            f"| earlier reviewer's tracked changes dropped | {len(dropped)} | flagged as `prior-change` in {flagged} of {len(dropped)} |",
        ]
        if cc:
            lines += ["",
                      f"All {len(cc)} wrong redlines are drafts where an edit changed the date inside a date content control "
                      f"({len(cc)} of {sum('content control' in kinds_of[s] for s in made)} such drafts). Word's Compare writes the old date as "
                      "a tracked deletion outside the control and puts the new date inside it with no tracked insertion, so "
                      "Word's own Reject All gives “1 March 202715 March 2027”. `verify` reports the new date as text added "
                      "with no tracked change."]
        if dropped:
            lines += ["", "Word's Compare works on the accepted text of each draft, so in drafts that already carried a "
                          "counterparty's tracked changes its redline silently accepts them. That is expected of Compare, "
                          "and exactly what `prior-change` exists to catch."]
        for s, w in right.items():
            extra = [f for f in w["compare_findings"] if not (prior_of[s] and f.startswith("prior-change"))]
            if extra:
                lines.append(f"  - false alarm, seed {s}: {extra[:2]}")
    else:
        lines.append("Not run in this report. It needs Windows with Word; see `bench/word_check.ps1`.")

    lines += ["", "## Catching redlines that lie", "",
              "Each mistake is planted into a correct redline, one at a time, and `verify` must name it with the right finding.",
              "Only the last one needs the intended text; the others are found from the original and the redline alone.", ""]
    header = "| Planted mistake | Expected finding | redline's redlines |" + (" Word's redlines |" if word_plants else "")
    lines += [header, "|---|---|---:|" + ("---:|" if word_plants else "")]
    mine, theirs = defaultdict(list), defaultdict(list)
    for p in plants:
        mine[p["plant"]].append(p["caught"])
    for p in word_plants:
        theirs[p["plant"]].append(p["caught"])
    for name, (_, kind, _) in P.PLANTS.items():
        a = mine.get(name, [])
        row = f"| {name} | `{kind}` | {sum(a)} of {len(a)} |"
        if word_plants:
            b = theirs.get(name, [])
            row += f" {sum(b)} of {len(b)} |" if b else " - |"
        lines.append(row)
    total_mine = sum(p["caught"] for p in plants)
    lines += ["", f"Caught: {total_mine} of {len(plants)} on redline's own redlines"
              + (f", {sum(p['caught'] for p in word_plants)} of {len(word_plants)} on Word's." if word_plants else ".")]
    lines += ["", f"The Python side of the run took {seconds:.0f} s on one core" + ("; Word's checks run separately." if word else "."), ""]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")


if __name__ == "__main__":
    sys.exit(main())
