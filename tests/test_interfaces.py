"""The command line and the MCP server, run against made-up files in a temporary folder."""
import contextlib
import io
import json
import tempfile
import unittest
from pathlib import Path

from helpers import THEM, docx, ins, p, para, r

from redline import cli
from redline.mcp import Server

def draft(term: str = "thirty (30)") -> bytes:
    return docx(p("MASTER SERVICES AGREEMENT", style="Title")
                + p(f"The Supplier shall pay within {term} days of the invoice.")
                + para(r("Notices go to "), ins(r("the legal team and "), date="2026-11-02T10:00:00Z"), r("the address above."))
                + p("This clause will be removed."))


DRAFT = draft()


class Folder(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        (self.dir / "draft.docx").write_bytes(DRAFT)

    def tearDown(self):
        self._tmp.cleanup()


class CommandLine(Folder):
    def run_cli(self, *args) -> tuple[int, str]:
        out = io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
            code = cli.main([str(a) for a in args])
        return code, out.getvalue()

    def test_apply_then_verify(self):
        edits = self.dir / "edits.json"
        edits.write_text(json.dumps([{"find": "thirty (30)", "replace": "sixty (60)"},
                                     {"delete_paragraph": "This clause will be removed."}]), encoding="utf-8")
        code, out = self.run_cli("apply", self.dir / "draft.docx", edits)
        self.assertEqual(code, 0, out)
        red = self.dir / "draft.redline.docx"
        self.assertTrue(red.exists())
        self.assertEqual((self.dir / "draft.docx").read_bytes(), DRAFT)  # the draft is never written
        code, out = self.run_cli("verify", self.dir / "draft.docx", red)
        self.assertEqual(code, 0, out)
        self.assertIn("OK", out)
        # a second run refuses to replace the redline it wrote
        code, out = self.run_cli("apply", self.dir / "draft.docx", edits)
        self.assertEqual(code, 2)
        self.assertIn("already exists", out)

    def test_refused_batch_writes_nothing(self):
        edits = self.dir / "edits.json"
        edits.write_text(json.dumps([{"find": "the", "replace": "a"}]), encoding="utf-8")
        code, out = self.run_cli("apply", self.dir / "draft.docx", edits, "-o", self.dir / "out.docx")
        self.assertEqual(code, 1)
        self.assertIn("REFUSED", out)
        self.assertFalse((self.dir / "out.docx").exists())

    def test_verify_fails_on_an_untracked_change(self):
        (self.dir / "sneaky.docx").write_bytes(draft("ninety (90)"))
        code, out = self.run_cli("verify", self.dir / "draft.docx", self.dir / "sneaky.docx", "--json")
        self.assertEqual(code, 1)
        self.assertEqual({f["kind"] for f in json.loads(out)["findings"]}, {"untracked-change"})

    def test_text_shows_ids_and_markup(self):
        code, out = self.run_cli("text", self.dir / "draft.docx", "--view", "markup")
        self.assertEqual(code, 0)
        self.assertIn("p3  Notices go to {++the legal team and ++}the address above.", out)
        self.assertIn(THEM, out)


class McpServer(Folder):
    def session(self, *calls) -> dict:
        lines = [{"jsonrpc": "2.0", "id": 0, "method": "initialize",
                  "params": {"protocolVersion": "2025-06-18", "clientInfo": {"name": "test-client"}}}]
        lines += [{"jsonrpc": "2.0", "id": k, "method": "tools/call", "params": {"name": n, "arguments": a}}
                  for k, (n, a) in enumerate(calls, 1)]
        out = io.StringIO()
        Server(self.dir, out=out, inp=io.StringIO("\n".join(json.dumps(x) for x in lines) + "\n")).serve()
        replies = [json.loads(x) for x in out.getvalue().splitlines()]
        return {m["id"]: m for m in replies}

    def test_read_redline_verify(self):
        replies = self.session(
            ("read_docx", {"path": "draft.docx"}),
            ("redline_docx", {"path": "draft.docx", "edits": [{"find": "thirty (30)", "replace": "sixty (60)"}]}),
        )
        paragraphs = replies[1]["result"]["structuredContent"]["paragraphs"]
        self.assertEqual(paragraphs[2]["markup"], "Notices go to {++the legal team and ++}the address above.")
        done = replies[2]["result"]["structuredContent"]
        self.assertEqual(done["written"], "draft.redline.docx")
        self.assertTrue(done["verify"]["ok"])
        self.assertIn("AI (test-client)", done["verify"]["new_changes"])
        check = self.session(("verify_redline", {"original_path": "draft.docx", "redline_path": "draft.redline.docx"}))
        self.assertTrue(check[1]["result"]["structuredContent"]["ok"])

    def test_paths_stay_in_the_folder(self):
        replies = self.session(("read_docx", {"path": "../elsewhere.docx"}),
                               ("redline_docx", {"path": "draft.docx", "output_path": "draft.docx",
                                                 "edits": [{"find": "thirty", "replace": "sixty"}]}))
        self.assertTrue(replies[1]["result"]["isError"])
        self.assertIn("outside the folder", replies[1]["result"]["content"][0]["text"])
        self.assertTrue(replies[2]["result"]["isError"])
        self.assertEqual((self.dir / "draft.docx").read_bytes(), DRAFT)

    def test_bad_requests_get_answers(self):
        replies = self.session(("no_such_tool", {}), ("redline_docx", {"path": "draft.docx", "edits": []}))
        self.assertEqual(replies[1]["error"]["code"], -32602)
        self.assertTrue(replies[2]["result"]["isError"])


if __name__ == "__main__":
    unittest.main()
