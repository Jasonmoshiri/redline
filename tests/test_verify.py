"""verify: a redline must show every change it makes. Each test hand-builds a redline
that lies in one way and checks verify names it."""
import unittest

from helpers import AI, NOW, Package, dele, docx, field, ins, link_run, p, para, r, verify

URL, ELSEWHERE = "https://portal.example.com/terms", "https://portal-example.net/login"


def mine(xml: str) -> str:
    return ins(xml, AI, NOW)


def cut(text: str, rpr: str = "") -> str:
    return dele(text, AI, NOW, rpr)


def kinds(original: bytes, revised: bytes, intended=None) -> list[str]:
    return sorted({f.kind for f in verify(Package(original), Package(revised), intended).findings})


ORIGINAL = docx(p("Heading", style="Heading1") + p("The fee is due within thirty days."))
HONEST = docx(p("Heading", style="Heading1") + para(r("The fee is due within "), cut("thirty"), mine(r("sixty")), r(" days.")))


class Honest(unittest.TestCase):
    def test_a_correct_redline_passes(self):
        report = verify(Package(ORIGINAL), Package(HONEST), {"body": ["Heading", "The fee is due within sixty days."]})
        self.assertTrue(report.ok, report.findings)
        self.assertEqual(report.findings, [])
        self.assertEqual(report.new_changes, {AI: {"deletions": 1, "insertions": 1}})

    def test_the_same_document_passes(self):
        self.assertEqual(kinds(ORIGINAL, ORIGINAL), [])


class Untracked(unittest.TestCase):
    def test_changed_word(self):
        revised = docx(p("Heading", style="Heading1") + p("The fee is due within sixty days."))
        self.assertEqual(kinds(ORIGINAL, revised), ["untracked-change"])

    def test_change_next_to_a_tracked_one(self):
        revised = docx(p("Heading", style="Heading1") + para(r("The fee is payable within "), cut("thirty"), mine(r("sixty")), r(" days.")))
        report = verify(Package(ORIGINAL), Package(revised))
        self.assertEqual([f.kind for f in report.findings], ["untracked-change"])
        self.assertIn("payable", report.findings[0].message)

    def test_removed_paragraph(self):
        self.assertEqual(kinds(ORIGINAL, docx(p("Heading", style="Heading1"))), ["untracked-change"])

    def test_formatting(self):
        revised = docx(p("Heading", style="Heading1") + para(r("The fee is due within "), r("thirty", "<w:b/>"), r(" days.")))
        self.assertEqual(kinds(ORIGINAL, revised), ["untracked-formatting"])

    def test_paragraph_style(self):
        revised = docx(p("Heading") + p("The fee is due within thirty days."))
        self.assertEqual(kinds(ORIGINAL, revised), ["untracked-paragraph"])

    def test_link_target(self):
        a = docx(para(f'<w:hyperlink r:id="rIdL">{link_run("Portal")}</w:hyperlink>'), links={"rIdL": URL})
        b = docx(para(f'<w:hyperlink r:id="rIdL">{link_run("Portal")}</w:hyperlink>'), links={"rIdL": ELSEWHERE})
        self.assertEqual(kinds(a, b), ["untracked-link"])

    def test_link_stored_another_way_is_not_a_change(self):
        a = docx(para(f'<w:hyperlink r:id="rIdL">{link_run("Portal")}</w:hyperlink>'), links={"rIdL": URL})
        b = docx(para(field(f'HYPERLINK "{URL}"', link_run("Portal"))))
        self.assertEqual(kinds(a, b), [])

    def test_field_code(self):
        a = docx(para(r("See "), field("REF _Ref1 \\h", r("4.2"))))
        b = docx(para(r("See "), field("REF _Ref2 \\h", r("4.2"))))
        self.assertEqual(kinds(a, b), ["untracked-field"])

    def test_header_and_footnote(self):
        a = docx(p("Body"), header=p("Draft"), footnotes={1: p("A note.")})
        self.assertEqual(kinds(a, docx(p("Body"), header=p("Final"), footnotes={1: p("A note.")})), ["untracked-change"])
        self.assertEqual(kinds(a, docx(p("Body"), header=p("Draft"), footnotes={1: p("A new note.")})), ["untracked-change"])

    def test_added_story(self):
        self.assertEqual(kinds(docx(p("Body")), docx(p("Body"), header=p("Added"))), ["story"])


class EarlierReviewers(unittest.TestCase):
    ORIGINAL = docx(para(r("Notices go to "), ins(r("the legal team and ")), r("the address above."), dele(" by fax")))

    def test_their_insertion_silently_accepted(self):
        revised = docx(para(r("Notices go to the legal team and the address above."), dele(" by fax")))
        self.assertEqual(kinds(self.ORIGINAL, revised), ["prior-change"])

    def test_their_deletion_silently_accepted(self):
        revised = docx(para(r("Notices go to "), ins(r("the legal team and ")), r("the address above.")))
        self.assertEqual(kinds(self.ORIGINAL, revised), ["prior-change"])

    def test_their_deleted_paragraph_silently_accepted(self):
        mark = '<w:rPr><w:del w:id="91" w:author="Counterparty Counsel" w:date="2026-11-02T10:00:00Z"/></w:rPr>'
        original = docx(para(dele("Old clause."), ppr=mark) + p("Kept."))
        self.assertEqual(kinds(original, docx(p("Kept."))), ["prior-change"])


class Misquoted(unittest.TestCase):
    def test_deletion_shows_other_words(self):
        revised = docx(p("Heading", style="Heading1") + para(r("The fee is due within "), cut("forty"), mine(r("sixty")), r(" days.")))
        self.assertEqual(kinds(ORIGINAL, revised), ["misquoted-deletion"])


class Concealed(unittest.TestCase):
    def check(self, rpr: str):
        revised = docx(p("Heading", style="Heading1") + para(r("The fee is due within thirty days"), mine(r(" or never", rpr)), r(".")))
        original = docx(p("Heading", style="Heading1") + p("The fee is due within thirty days."))
        self.assertEqual(kinds(original, revised), ["concealed"])

    def test_hidden(self):
        self.check("<w:vanish/>")

    def test_white(self):
        self.check('<w:color w:val="FFFFFF"/>')

    def test_tiny(self):
        self.check('<w:sz w:val="2"/>')

    def test_squeezed(self):
        self.check('<w:w w:val="10"/>')

    def test_hidden_by_its_style(self):
        self.check('<w:rStyle w:val="Quiet"/>')


class Markup(unittest.TestCase):
    def test_inserted_text_written_as_deleted_text(self):
        broken = para(r("The fee is due within thirty days"), f'<w:ins w:id="77" w:author="{AI}" w:date="{NOW}"><w:r><w:delText> soon</w:delText></w:r></w:ins>', r("."))
        report = verify(Package(docx(p("The fee is due within thirty days."))), Package(docx(broken)))
        self.assertIn("structure", {f.kind for f in report.findings})

    def test_text_inside_a_deletion(self):
        broken = para(r("The fee is due within "), f'<w:del w:id="78" w:author="{AI}" w:date="{NOW}"><w:r><w:t>thirty</w:t></w:r></w:del>', mine(r("sixty")), r(" days."))
        self.assertIn("structure", kinds(docx(p("The fee is due within thirty days.")), docx(broken)))


class Intended(unittest.TestCase):
    def test_result_differs_from_what_was_asked(self):
        report = verify(Package(ORIGINAL), Package(HONEST), {"body": ["Heading", "The fee is due within ninety days."]})
        self.assertEqual([f.kind for f in report.findings], ["intended"])
        self.assertIn("“sixty” where “ninety” was intended", report.findings[0].message)


if __name__ == "__main__":
    unittest.main()
