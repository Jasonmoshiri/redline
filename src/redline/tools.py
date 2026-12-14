"""What redline does, as plain functions over file paths.

The command line and the MCP server are thin layers over these three:

    read_docx      the paragraphs an edit can target, with ids, and any tracked
                   changes already in the file
    redline_docx   apply edits as tracked changes, check the result with verify,
                   and write it to a new file only if the check passes
    verify_redline check any redline (from redline, Word or anything else)
                   against its original
"""
from __future__ import annotations

import os
import tempfile
from pathlib import Path

from . import views
from .apply import Document, EditError, apply_edits
from .ooxml import DocxError, Package
from .verify import KINDS, describe_counts, verify

MAX_BYTES = 64 * 1024 * 1024


class ToolError(Exception):
    """A problem with the request itself (a path, a file, the edit list), in words a person can act on."""


def read_bytes(path: Path) -> bytes:
    if path.suffix.lower() not in (".docx", ".docm", ".dotx"):
        raise ToolError(f"{path.name} is not a Word file (.docx)")
    if not path.is_file():
        raise ToolError(f"no file at {path}")
    if path.stat().st_size > MAX_BYTES:
        raise ToolError(f"{path.name} is larger than {MAX_BYTES // (1024 * 1024)} MB")
    return path.read_bytes()


def load(path: Path, data: bytes | None = None) -> Package:
    try:
        return Package(read_bytes(path) if data is None else data, path.name)
    except DocxError as e:
        raise ToolError(f"{path.name} can't be read as a Word file: {e}") from e


# -- read --------------------------------------------------------------------------------
def read_docx(path: Path, story: str | None = None, markup: bool = True) -> dict:
    """Every paragraph an edit can target. `text` is what a reader sees now, with earlier
    tracked changes accepted: edits are matched against it. `markup` shows those earlier
    changes in CriticMarkup ({++added++}, {--removed--})."""
    pkg = load(path)
    doc = Document(pkg)
    found = views.stories(pkg)
    marked: dict[str, list[str]] = {}
    if markup:
        for key, st in found.items():
            lines = views.markup(st.view(views.keep_all))
            if len(lines) == len(doc.by_story.get(key, [])):
                marked[key] = lines
    out = []
    for para in doc.paragraphs:
        if story and para.story != story:
            continue
        item = {"id": para.id, "story": para.story, "text": para.text}
        k = doc.by_story[para.story].index(para)
        if para.story in marked and marked[para.story][k] != para.text:
            item["markup"] = marked[para.story][k]
        if para.mark_deleted:
            item["deleted"] = True
        out.append(item)
    earlier: dict[str, int] = {}
    for _, rev in views.revisions(pkg):
        earlier[rev.author or "(no author)"] = earlier.get(rev.author or "(no author)", 0) + 1
    return {"file": path.name, "stories": sorted({p["story"] for p in out}, key=_story_order),
            "paragraphs": out, "tracked_changes": earlier}


def _story_order(key: str):
    return (0 if key == "body" else 1 if key.startswith("header") else 2 if key.startswith("footer") else 3, key)


# -- redline -----------------------------------------------------------------------------
def default_output(src: Path) -> Path:
    return src.with_name(f"{src.stem}.redline{src.suffix}")


def redline_docx(src: Path, edits, out: Path | None = None, author: str | None = None, date: str | None = None,
                 overwrite: bool = False, partial: bool = False) -> dict:
    """Apply `edits` to `src` as tracked changes and write `out`, never `src` itself.

    Nothing is written when any edit is refused (unless partial), when the edits change
    nothing, or when verify finds a problem in the result."""
    out = out or default_output(src)
    if out.resolve() == src.resolve():
        raise ToolError("the output must be a new file; redline never writes over the draft it reads")
    if out.suffix.lower() != ".docx":
        raise ToolError("the output must be a .docx file")
    if out.exists() and not overwrite:
        raise ToolError(f"{out.name} already exists; choose another output or allow overwriting it")
    original = read_bytes(src)
    pkg = load(src, original)
    try:
        result = apply_edits(pkg, edits, author=author, date=date, partial=partial)
    except EditError as e:
        raise ToolError(str(e)) from e
    reply = {"written": None, "applied": result.applied, "refused": result.refused}
    if result.refused and not partial:
        reply["message"] = (f"{len(result.refused)} edit(s) can't be applied safely, so nothing was written. "
                            "Fix or drop those edits and try again (or allow a partial batch).")
        return reply
    if not result.changed:
        reply["message"] = "the edits change nothing, so nothing was written"
        return reply
    data = pkg.save()
    report = verify(Package(original), Package(data), result.intended)
    reply["verify"] = report.as_dict()
    if not report.ok:
        reply["message"] = ("redline's own check found a problem in the result, so nothing was written. "
                            "This is a bug in redline; the findings say where.")
        return reply
    _write_atomic(out, data)
    reply["written"] = str(out)
    reply["message"] = f"wrote {out.name}: {_count(report.new_changes)}; verify found nothing wrong"
    return reply


def _count(new: dict[str, dict[str, int]]) -> str:
    total: dict[str, int] = {}
    for kinds in new.values():
        for k, n in kinds.items():
            total[k] = total.get(k, 0) + n
    return describe_counts(total)


def _write_atomic(path: Path, data: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".redline-", suffix=".docx", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.replace(tmp, path)
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


# -- verify ------------------------------------------------------------------------------
def intended_text(value) -> dict[str, list[str]] | None:
    """The intended text, as {story: [paragraph, ...]}, a list of body paragraphs, or one string."""
    if value is None:
        return None
    if isinstance(value, str):
        return {"body": [line for line in value.splitlines() if line.strip()]}
    if isinstance(value, list) and all(isinstance(x, str) for x in value):
        return {"body": list(value)}
    if isinstance(value, dict) and all(isinstance(k, str) and isinstance(v, list) and all(isinstance(x, str) for x in v)
                                       for k, v in value.items()):
        return value
    raise ToolError('intended must be text, a list of paragraphs, or {"body": [...], "footnote 1": [...]}')


def verify_redline(original: Path, revised: Path, intended=None) -> dict:
    o, r = load(original), load(revised)
    report = verify(o, r, intended_text(intended))
    return report.as_dict()


def kinds() -> dict[str, str]:
    return dict(KINDS)
