"""Command line: apply edits as tracked changes, verify a redline, show a document's text,
run the MCP server, print client config."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__, views
from .tools import ToolError, default_output, load, read_docx, redline_docx, verify_redline
from .verify import describe_counts

SNIPPETS = {
    "claude": "claude mcp add redline -- redline serve --root .",
    "codex": '[mcp_servers.redline]\ncommand = "redline"\nargs = ["serve", "--root", "/path/to/your/documents"]\n\n# in ~/.codex/config.toml',
    "gemini": '{\n  "mcpServers": {\n    "redline": { "command": "redline", "args": ["serve", "--root", "/path/to/your/documents"] }\n  }\n}\n\n// in ~/.gemini/settings.json',
    "cursor": '{\n  "mcpServers": {\n    "redline": { "command": "redline", "args": ["serve", "--root", "${workspaceFolder}"] }\n  }\n}\n\n// in .cursor/mcp.json',
    "desktop": '{\n  "mcpServers": {\n    "redline": { "command": "redline", "args": ["serve", "--root", "/path/to/your/documents"] }\n  }\n}\n\n// in claude_desktop_config.json (Settings > Developer > Edit Config)',
}


def format_findings(report: dict) -> str:
    lines = []
    findings = report["findings"]
    errors = [f for f in findings if f["severity"] == "error"]
    if report["ok"]:
        lines.append("OK: every change in this redline is tracked" + (f" ({len(findings)} warning(s))" if findings else ""))
    else:
        counts: dict[str, int] = {}
        for f in errors:
            counts[f["kind"]] = counts.get(f["kind"], 0) + 1
        lines.append(f"FAIL: {len(errors)} problem(s): " + ", ".join(f"{k} x{n}" for k, n in counts.items()))
    for f in findings:
        where = f["story"] + (f" para {f['paragraph']}" if f["paragraph"] else "")
        lines.append(f"  [{f['kind']}] {where}: {f['message']}" + ("  (warning)" if f["severity"] != "error" else ""))
    for author, kinds in report["new_changes"].items():
        lines.append(f"New tracked changes by {author}: {describe_counts(kinds)}")
    if report["earlier_changes"]:
        lines.append("Earlier tracked changes in the original: "
                     + ", ".join(f"{a} ({n})" for a, n in report["earlier_changes"].items())
                     + ("; see the prior-change findings for any that were lost"
                        if any(f["kind"] == "prior-change" for f in findings) else ""))
    return "\n".join(lines)


def format_apply(reply: dict) -> str:
    lines = []
    for a in reply["applied"]:
        if "before" in a:
            lines.append(f"  edit {a['edit']} {a['paragraph']}: “{a['before']}” -> “{a['after']}”")
        elif "deleted_paragraph" in a:
            lines.append(f"  edit {a['edit']} {a['paragraph']}: paragraph deleted")
        else:
            kind = "insert_after" if "insert_after" in a else "insert_before"
            lines.append(f"  edit {a['edit']} {a['paragraph']}: new paragraph {kind.split('_')[1]} it: “{a[kind]}”")
    for r in reply["refused"]:
        lines.append(f"  edit {r['edit']} REFUSED: {r['reason']}")
    if "verify" in reply and not reply["verify"]["ok"]:
        lines.append(format_findings(reply["verify"]))
    lines.append(reply["message"])
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="redline", description="AI edits to Word files as honest tracked changes, and a check that proves a redline honest.")
    p.add_argument("--version", action="version", version=f"redline {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("apply", help="apply edits from a JSON file as tracked changes, then verify the result")
    a.add_argument("draft", type=Path, help="the .docx to edit (never written to)")
    a.add_argument("edits", type=Path, help='JSON: [{"find": "...", "replace": "..."}, ...] or {"author": ..., "edits": [...]}; - for stdin')
    a.add_argument("-o", "--output", type=Path, help="where to write the redline (default: DRAFT.redline.docx)")
    a.add_argument("--author", help='name on the tracked changes (default: the edit file\'s "author", else "AI")')
    a.add_argument("--date", help="ISO time on the tracked changes (default: now, UTC)")
    a.add_argument("--partial", action="store_true", help="apply the edits that can be applied even if others are refused")
    a.add_argument("--overwrite", action="store_true", help="replace OUTPUT if it already exists")
    a.add_argument("--json", action="store_true", help="print JSON")

    v = sub.add_parser("verify", help="check that a redline shows every change it makes")
    v.add_argument("original", type=Path)
    v.add_argument("redline", type=Path)
    v.add_argument("--intended", type=Path, help="text file (one paragraph per line) or JSON {story: [paragraphs]} that accepting all changes must give")
    v.add_argument("--json", action="store_true", help="print JSON")

    t = sub.add_parser("text", help="show a document's paragraphs with the ids edits can use")
    t.add_argument("docx", type=Path)
    t.add_argument("--view", choices=["current", "markup", "accept", "reject"], default="current",
                   help="current: as a reader sees it now (edits match this); markup: tracked changes in CriticMarkup; "
                        "accept/reject: with every tracked change accepted or rejected")
    t.add_argument("--story", help="only this story, such as body, footnote 1 or header (section 1)")
    t.add_argument("--json", action="store_true", help="print JSON")

    s = sub.add_parser("serve", help="run the MCP server on stdio")
    s.add_argument("--root", type=Path, default=Path.cwd(), help="the folder the server may read and write .docx files in (default: here)")
    cf = sub.add_parser("config", help="print the MCP config for a client")
    cf.add_argument("client", choices=sorted(SNIPPETS))
    args = p.parse_args(argv)

    if args.cmd == "serve":
        from .mcp import main as serve

        serve(args.root)
        return 0
    if args.cmd == "config":
        print(SNIPPETS[args.client])
        return 0
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    try:
        return _run(args)
    except ToolError as e:
        print(f"redline: {e}", file=sys.stderr)
        return 2


def _run(args) -> int:
    if args.cmd == "apply":
        raw = sys.stdin.read() if str(args.edits) == "-" else _read_text(args.edits)
        try:
            edits = json.loads(raw)
        except ValueError as e:
            raise ToolError(f"the edits are not valid JSON: {e}") from e
        reply = redline_docx(args.draft, edits, args.output or default_output(args.draft), args.author, args.date,
                             overwrite=args.overwrite, partial=args.partial)
        print(json.dumps(reply, indent=1, ensure_ascii=False) if args.json else format_apply(reply))
        return 0 if reply["written"] else 1

    if args.cmd == "verify":
        intended = None
        if args.intended:
            raw = _read_text(args.intended)
            try:
                intended = json.loads(raw) if args.intended.suffix.lower() == ".json" else raw
            except ValueError as e:
                raise ToolError(f"{args.intended.name} is not valid JSON: {e}") from e
        report = verify_redline(args.original, args.redline, intended)
        print(json.dumps(report, indent=1, ensure_ascii=False) if args.json else format_findings(report))
        return 0 if report["ok"] else 1

    # text
    if args.view in ("current", "markup"):
        info = read_docx(args.docx, args.story, markup=args.view == "markup")
        if args.json:
            print(json.dumps(info, indent=1, ensure_ascii=False))
            return 0
        story = None
        for para in info["paragraphs"]:
            if para["story"] != story:
                story = para["story"]
                print(f"--- {story}")
            text = para.get("markup", para["text"]) if args.view == "markup" else para["text"]
            print(f"{para['id']:>8}  {text}")
        if info["tracked_changes"]:
            print("--- tracked changes already in the file: "
                  + ", ".join(f"{a} ({n})" for a, n in info["tracked_changes"].items()))
        return 0
    decide = views.accept_all if args.view == "accept" else views.reject_all
    out = {k: v for k, v in views.texts(load(args.docx), decide).items() if not args.story or k == args.story}
    if args.json:
        print(json.dumps(out, indent=1, ensure_ascii=False))
    else:
        for key, lines in out.items():
            print(f"--- {key}")
            for line in lines:
                print(line)
    return 0


def _read_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8-sig")
    except OSError as e:
        raise ToolError(f"can't read {path}: {e.strerror or e}") from e
