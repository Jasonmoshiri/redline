"""A Model Context Protocol server on stdio, with only the standard library.

Messages are JSON-RPC 2.0, one per line. stdout carries nothing but protocol
messages; anything for people goes to stderr. Every path a client sends is read
inside one folder (--root), and the server never writes over the draft it edits.
"""
from __future__ import annotations

import json
import sys
import threading
import traceback
from pathlib import Path

from . import __version__
from .ooxml import DocxError
from .tools import ToolError, default_output, read_docx, redline_docx, verify_redline

VERSIONS = ["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"]
MAX_EDITS = 500

INSTRUCTIONS = (
    "redline edits Word files as tracked changes a reviewer can accept or reject, and checks redlines for changes "
    "that were made without a mark. Call read_docx first: edits match the text it returns (what a reader sees now), "
    "and paragraph ids like p12 or footnote1.p1 come from it. Then call redline_docx with all the edits for the "
    "document in one batch. A batch is all or nothing: if any edit is refused (text not found, found more than "
    "once, crossing a paragraph break, or touching a field result or an object) nothing is written, and each "
    "refusal says why; fix those edits and call again. The draft is never overwritten; the redline goes to a new "
    "file, and is written only if verify finds every change tracked. Use verify_redline on redlines from anywhere "
    "else (another tool, a person, Word's Compare) before trusting them."
)

_EDIT = {
    "type": "object",
    "description": (
        "One of: {find, replace} to change text (replace '' deletes; add all: true for every match, occurrence: n "
        "for the n-th, in: a paragraph id or story to search only there); {paragraph: id, text} to rewrite a "
        "paragraph; {insert_after: id or text, text} or {insert_before: ..., text} for a new paragraph; "
        "{delete_paragraph: id or text}."
    ),
    "properties": {
        "find": {"type": "string"}, "replace": {"type": "string"}, "all": {"type": "boolean"},
        "occurrence": {"type": "integer", "minimum": 1}, "in": {"type": "string"},
        "paragraph": {"type": "string"}, "text": {"type": "string"},
        "insert_after": {"type": "string"}, "insert_before": {"type": "string"}, "delete_paragraph": {"type": "string"},
    },
    "additionalProperties": False,
}
_READ_ONLY = {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False}

TOOLS = [
    {
        "name": "read_docx",
        "title": "Read a Word document",
        "description": (
            "The paragraphs of a .docx with the ids edits can target: body, headers, footers, footnotes and "
            "endnotes, table cells included. 'text' is what a reader sees now, with earlier tracked changes "
            "accepted; 'markup' shows those changes as {++added++} and {--removed--}."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "the .docx, relative to the server's folder"},
                "story": {"type": "string", "description": "only this story, such as body or footnote 1"},
                "markup": {"type": "boolean", "description": "include earlier tracked changes (default true)"},
            },
            "required": ["path"],
            "additionalProperties": False,
        },
        "outputSchema": {"type": "object", "properties": {"file": {"type": "string"}, "paragraphs": {"type": "array"},
                                                          "tracked_changes": {"type": "object"}}},
        "annotations": {"title": "Read a Word document", **_READ_ONLY},
    },
    {
        "name": "redline_docx",
        "title": "Edit a Word document with tracked changes",
        "description": (
            "Apply a batch of text edits to a .docx as word-level tracked changes and write the redline to a new "
            "file (default: NAME.redline.docx). Earlier reviewers' tracked changes stay in place. All or nothing: "
            "if any edit can't be applied safely nothing is written and each refusal says why. The result is "
            "checked with verify before it is written."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "the draft .docx, relative to the server's folder; never written to"},
                "edits": {"type": "array", "items": _EDIT, "minItems": 1, "maxItems": MAX_EDITS},
                "output_path": {"type": "string", "description": "where to write the redline (a new .docx)"},
                "author": {"type": "string", "description": "the name on the tracked changes"},
                "overwrite": {"type": "boolean", "description": "replace output_path if it exists (default false)"},
                "partial": {"type": "boolean", "description": "apply what can be applied even if some edits are refused (default false)"},
            },
            "required": ["path", "edits"],
            "additionalProperties": False,
        },
        "outputSchema": {"type": "object", "properties": {"written": {"type": ["string", "null"]}, "applied": {"type": "array"},
                                                          "refused": {"type": "array"}, "message": {"type": "string"},
                                                          "verify": {"type": "object"}}},
        "annotations": {"title": "Edit a Word document with tracked changes", "readOnlyHint": False,
                        "destructiveHint": False, "idempotentHint": False, "openWorldHint": False},
    },
    {
        "name": "verify_redline",
        "title": "Check a redline for untracked changes",
        "description": (
            "Check that a redline shows every change it makes: reject only the tracked changes that are new since "
            "the original and the result must be the original exactly (text, formatting, links, fields, paragraph "
            "settings, earlier reviewers' marks). Also flags tracked insertions made hard to see (hidden, white, "
            "tiny), broken revision markup, and, given the intended text, a result that differs from it."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "original_path": {"type": "string", "description": "the draft before the edits"},
                "redline_path": {"type": "string", "description": "the redline to check"},
                "intended": {"description": "optional: what accepting every change must give, as text (one paragraph per line), "
                                            "a list of paragraphs, or {story: [paragraphs]}"},
            },
            "required": ["original_path", "redline_path"],
            "additionalProperties": False,
        },
        "outputSchema": {"type": "object", "properties": {"ok": {"type": "boolean"}, "findings": {"type": "array"},
                                                          "new_changes": {"type": "object"}, "earlier_changes": {"type": "object"}}},
        "annotations": {"title": "Check a redline for untracked changes", **_READ_ONLY},
    },
]


class Server:
    def __init__(self, root: Path, out=None, inp=None):
        self.root = Path(root).resolve()
        self.out = out or sys.stdout
        self.inp = inp or sys.stdin
        self.version = VERSIONS[0]
        self.client = ""
        self._write = threading.Lock()
        self._files = threading.Lock()  # one tool call on the files at a time
        self._threads: list[threading.Thread] = []

    # -- transport ---------------------------------------------------------------
    def send(self, msg: dict | list) -> None:
        line = json.dumps(msg, ensure_ascii=False, separators=(",", ":"))
        with self._write:
            self.out.write(line + "\n")
            self.out.flush()

    def serve(self) -> None:
        for line in self.inp:
            line = line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except ValueError:
                self.send(_error(None, -32700, "parse error: not JSON"))
                continue
            if isinstance(msg, list):  # a batch (2025-03-26): answered together
                if not msg:
                    self.send(_error(None, -32600, "empty batch"))
                    continue
                replies = [r for r in (self.handle(m) for m in msg) if r is not None]
                if replies:
                    self.send(replies)
                continue
            if isinstance(msg, dict) and msg.get("method") == "tools/call" and "id" in msg:
                t = threading.Thread(target=lambda m=msg: self._reply(m), daemon=True)
                t.start()
                self._threads.append(t)
                continue
            self._reply(msg)
        for t in self._threads:
            t.join(timeout=120)

    def _reply(self, msg) -> None:
        r = self.handle(msg)
        if r is not None:
            self.send(r)

    # -- protocol ----------------------------------------------------------------
    def handle(self, msg) -> dict | None:
        if not isinstance(msg, dict) or msg.get("jsonrpc") != "2.0":
            return _error(msg.get("id") if isinstance(msg, dict) else None, -32600, "invalid request: not JSON-RPC 2.0")
        method, mid, params = msg.get("method"), msg.get("id"), msg.get("params") or {}
        if "id" not in msg:  # a notification: never answered
            return None
        if not isinstance(method, str):
            return None if "result" in msg or "error" in msg else _error(mid, -32600, "invalid request: no method")
        try:
            if method == "initialize":
                return _ok(mid, self.initialize(params))
            if method == "ping":
                return _ok(mid, {})
            if method == "tools/list":
                return _ok(mid, {"tools": self.tools()})
            if method == "tools/call":
                return self.call(mid, params)
            if method in ("resources/list", "prompts/list"):
                return _ok(mid, {method.split("/")[0]: []})
            return _error(mid, -32601, f"method not found: {method}")
        except Exception as e:  # noqa: BLE001 - one bad request must not end the session
            print(traceback.format_exc(), file=sys.stderr)
            return _error(mid, -32603, f"internal error: {e}")

    def initialize(self, params: dict) -> dict:
        asked = params.get("protocolVersion")
        self.version = asked if asked in VERSIONS else VERSIONS[0]
        info = params.get("clientInfo") or {}
        self.client = str(info.get("name") or "")[:40] if isinstance(info, dict) else ""
        return {
            "protocolVersion": self.version,
            "capabilities": {"tools": {"listChanged": False}},
            "serverInfo": {"name": "redline", "title": "redline", "version": __version__},
            "instructions": INSTRUCTIONS,
        }

    def _structured(self) -> bool:
        return self.version >= "2025-06-18"

    def tools(self) -> list[dict]:
        if self._structured():
            return TOOLS
        return [{k: v for k, v in t.items() if k not in ("outputSchema", "title")} for t in TOOLS]

    def path(self, value, what: str) -> Path:
        """A client's path, resolved inside the root (symlinks followed first, so they can't lead out)."""
        if not isinstance(value, str) or not value.strip():
            raise ToolError(f"{what} must be a path to a .docx file")
        p = Path(value)
        p = (p if p.is_absolute() else self.root / p).resolve()
        if not p.is_relative_to(self.root):
            raise ToolError(f"{value} is outside the folder this server works in ({self.root})")
        return p

    def call(self, mid, params: dict) -> dict:
        name, args = params.get("name"), params.get("arguments") or {}
        if name not in {t["name"] for t in TOOLS}:
            return _error(mid, -32602, f"unknown tool: {name}")
        if not isinstance(args, dict):
            return self._fail(mid, "arguments must be an object")
        try:
            with self._files:
                if name == "read_docx":
                    payload = read_docx(self.path(args.get("path"), "path"), args.get("story"), bool(args.get("markup", True)))
                    text = "\n".join(f"{p['id']}: {p.get('markup', p['text'])}" for p in payload["paragraphs"])
                elif name == "redline_docx":
                    src = self.path(args.get("path"), "path")
                    out = self.path(args["output_path"], "output_path") if args.get("output_path") else default_output(src)
                    edits = args.get("edits")
                    if not isinstance(edits, list) or not edits:
                        raise ToolError("edits must be a non-empty list")
                    if len(edits) > MAX_EDITS:
                        raise ToolError(f"at most {MAX_EDITS} edits per call")
                    author = args.get("author") or (f"AI ({self.client})" if self.client else "AI")
                    payload = redline_docx(src, edits, out, str(author)[:80], None,
                                           overwrite=bool(args.get("overwrite")), partial=bool(args.get("partial")))
                    if payload["written"]:
                        payload["written"] = str(Path(payload["written"]).relative_to(self.root))
                    text = _apply_text(payload)
                else:
                    payload = verify_redline(self.path(args.get("original_path"), "original_path"),
                                             self.path(args.get("redline_path"), "redline_path"), args.get("intended"))
                    text = _verify_text(payload)
        except (ToolError, DocxError) as e:
            return self._fail(mid, str(e))
        content = [{"type": "text", "text": text}]
        if self._structured():
            return _ok(mid, {"content": content, "structuredContent": payload})
        content.append({"type": "text", "text": json.dumps(payload, ensure_ascii=False)})
        return _ok(mid, {"content": content})

    def _fail(self, mid, text: str) -> dict:
        return _ok(mid, {"content": [{"type": "text", "text": text}], "isError": True})


def _apply_text(p: dict) -> str:
    lines = [p["message"]]
    lines += [f"edit {r['edit']} refused: {r['reason']}" for r in p["refused"]]
    if "verify" in p and not p["verify"]["ok"]:
        lines += [f"[{f['kind']}] {f['message']}" for f in p["verify"]["findings"]]
    return "\n".join(lines)


def _verify_text(r: dict) -> str:
    if r["ok"] and not r["findings"]:
        head = "OK: every change in this redline is tracked."
    elif r["ok"]:
        head = f"OK, with {len(r['findings'])} warning(s)."
    else:
        head = f"FAIL: {sum(f['severity'] == 'error' for f in r['findings'])} problem(s)."
    return "\n".join([head] + [f"[{f['kind']}] {f['story']}: {f['message']}" for f in r["findings"]])


def _ok(mid, result: dict) -> dict:
    return {"jsonrpc": "2.0", "id": mid, "result": result}


def _error(mid, code: int, message: str) -> dict:
    return {"jsonrpc": "2.0", "id": mid, "error": {"code": code, "message": message}}


def main(root: Path | str = ".") -> None:
    # Windows consoles default to a legacy code page; the protocol is UTF-8.
    for stream in (sys.stdin, sys.stdout):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    Server(Path(root)).serve()
