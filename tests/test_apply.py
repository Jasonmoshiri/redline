"""The editing engine: word-level tracked changes, all-or-nothing batches, refusals."""
import re
import unittest

from helpers import (AI, THEM, Package, body, dele, document_xml, docx, edit, field, ins, link_run, p, para, parts, r,
                     verify, views)

URL = "https://portal.example.com/terms"


def honest(original: bytes, redline: bytes, intended) -> list[str]:
    return [f"{f.kind}: {f.message}" for f in verify(Package(original), Package(redline), intended).findings]


class WordLevel(unittest.TestCase):
    def test_small_changes_not_a_struck_sentence(self):
        doc = docx(p("The Supplier shall pay within thirty (30) days of the invoice."))
        result, red = edit(doc, [{"find": "thirty (30) days", "replace": "sixty (60) days"}])
        self.assertEqual(result.refused, [])
        xml = document_xml(red)
        self.assertEqual(re.findall(r"<w:delText[^>]*>([^<]*)<", xml), ["thirty", "30"])
        self.assertEqual(re.findall(r"<w:ins [^>]*><w:r>.*?<w:t[^>]*>([^<]*)<", xml), ["sixty", "60"])
        self.assertEqual(body(red), ["The Supplier shall pay within sixty (60) days of the invoice."])
        self.assertEqual(body(red, views.reject_all), body(doc))
        self.assertEqual(honest(doc, red, result.intended), [])

    def test_new_text_takes_the_formatting_it_replaces(self):
        doc = docx(para(r("The "), r("Supplier", "<w:b/>"), r(" shall pay.")))
        _, red = edit(doc, [{"find": "Supplier", "replace": "Vendor"}])
        self.assertRegex(document_xml(red), r"<w:ins [^>]*><w:r><w:rPr><w:b ?/></w:rPr><w:t[^>]*>Vendor<")

    def test_typographic_quotes_match_straight_ones(self):
        doc = docx(p("The Customer’s “consent” is needed."))
        result, red = edit(doc, [{"find": "Customer's \"consent\"", "replace": "Customer's \"written consent\""}])
        self.assertEqual(result.refused, [])
        self.assertIn("written", body(red)[0])

    def test_only_the_edited_parts_change(self):
        doc = docx(p("Alpha beta."), header=p("Head"), footnotes={1: p("Note")})
        _, red = edit(doc, [{"find": "beta", "replace": "gamma"}])
        a, b = parts(doc), parts(red)
        self.assertEqual({n for n in a if a[n] != b[n]}, {"word/document.xml"})

    def test_revision_ids_are_unique(self):
        doc = docx(para(r("one two three four five", '<w:b/><w:rPrChange w:id="7" w:author="X" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange>')))
        _, red = edit(doc, [{"find": "two", "replace": "2"}, {"find": "four", "replace": "4"}])
        ids = re.findall(r'<w:(?:ins|del|rPrChange)\b[^>]*w:id="(\d+)"', document_xml(red))
        self.assertEqual(len(ids), len(set(ids)), ids)


class EarlierChanges(unittest.TestCase):
    def setUp(self):
        self.doc = docx(para(r("Notices go to "), ins(r("the legal team and ")), r("the address above."), dele(" by fax")))

    def test_edit_inside_another_authors_insertion(self):
        result, red = edit(self.doc, [{"find": "legal team", "replace": "general counsel"}])
        self.assertEqual(result.refused, [])
        self.assertEqual(body(red), ["Notices go to the general counsel and the address above."])
        # rejecting only the new changes gives back the draft with the counterparty's marks in place
        new = lambda rev: "reject" if rev.author == AI else "keep"  # noqa: E731
        story = views.stories(Package(red))["body"]
        self.assertEqual(views.markup(story.view(new)), ["Notices go to {++the legal team and ++}the address above.{-- by fax--}"])
        self.assertEqual(honest(self.doc, red, result.intended), [])
        self.assertIn(f'w:author="{THEM}"', document_xml(red))

    def test_text_deleted_earlier_cant_be_matched(self):
        result, _ = edit(self.doc, [{"find": "by fax", "replace": "by post"}])
        self.assertEqual(len(result.refused), 1)
        self.assertIn("not found", result.refused[0]["reason"])


class Paragraphs(unittest.TestCase):
    def setUp(self):
        self.doc = docx(p("Heading", style="Heading1") + p("First clause.") + p("Second clause.") + p("Last."))

    def test_insert_and_delete(self):
        result, red = edit(self.doc, [{"insert_after": "First clause.", "text": "A new clause."},
                                      {"delete_paragraph": "Second clause."}])
        self.assertEqual(result.refused, [])
        self.assertEqual(body(red), ["Heading", "First clause.", "A new clause.", "Last."])
        self.assertEqual(body(red, views.reject_all), body(self.doc))
        self.assertEqual(honest(self.doc, red, result.intended), [])

    def test_rewrite_by_id(self):
        result, red = edit(self.doc, [{"paragraph": "p3", "text": "Second clause, as amended."}])
        self.assertEqual(body(red)[2], "Second clause, as amended.")
        self.assertEqual(honest(self.doc, red, result.intended), [])


class Refusals(unittest.TestCase):
    def setUp(self):
        self.doc = docx(
            p("The Supplier shall act. The Supplier shall report.")
            + para(r("As set out in Section "), field("REF _Ref1 \\h", r("4.2")), r(" above."))
            + para(r("See note"), '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>', r(" here."))
            + p("End of the clause.") + p("Next clause."),
            footnotes={1: p("A note.")})

    def refused(self, edits) -> str:
        result, red = edit(self.doc, edits)
        self.assertFalse(result.changed)
        self.assertEqual(parts(red), parts(self.doc))  # nothing at all was written
        self.assertEqual(len(result.refused), 1, result.refused)
        return result.refused[0]["reason"]

    def test_ambiguous(self):
        self.assertIn("appears 2 times", self.refused([{"find": "The Supplier shall", "replace": "The Vendor shall"}]))

    def test_not_found_with_a_hint(self):
        self.assertIn("different capitals or spacing", self.refused([{"find": "end of the clause", "replace": "x"}]))

    def test_across_a_paragraph_break(self):
        self.assertIn("crosses a paragraph break", self.refused([{"find": "clause. Next", "replace": "clause; next"}]))

    def test_field_result(self):
        self.assertIn("field", self.refused([{"find": "Section 4.2", "replace": "Section 4.3"}]))

    def test_object(self):
        self.assertIn("footnote reference", self.refused([{"find": "note￼ here", "replace": "note here"}]))

    def test_batch_is_all_or_nothing(self):
        result, red = edit(self.doc, [{"find": "End of", "replace": "Close of"}, {"find": "missing words", "replace": "x"}])
        self.assertEqual(parts(red), parts(self.doc))
        self.assertEqual([x["edit"] for x in result.refused], [2])
        result, red = edit(self.doc, [{"find": "End of", "replace": "Close of"}, {"find": "missing words", "replace": "x"}], partial=True)
        self.assertIn("Close of the clause.", body(red))

    def test_overlapping_edits(self):
        reason = self.refused([{"find": "End of the", "replace": "Close of the"}, {"find": "the clause.", "replace": "this clause."}])
        self.assertIn("overlaps edit 1", reason)


class Links(unittest.TestCase):
    """Replacing the first word of a link keeps the new word linked, whichever way the link is stored."""

    FORMS = {
        "w:hyperlink": lambda: docx(para(r("See the "), f'<w:hyperlink r:id="rIdL">{link_run("Example Portal")}</w:hyperlink>', r(") now.")),
                                    links={"rIdL": URL}),
        "HYPERLINK field": lambda: docx(para(r("See the "), field(f'HYPERLINK "{URL}"', link_run("Example Portal")), r(") now."))),
        "simple field": lambda: docx(para(r("See the "), f'<w:fldSimple w:instr=" HYPERLINK &quot;{URL}&quot; ">'
                                          f'{link_run("Example Portal")}</w:fldSimple>', r(") now."))),
    }

    def linked(self, data: bytes) -> str:
        chars = views.stories(Package(data))["body"].view(views.accept_all)[0].chars
        return "".join(c.ch for c in chars if dict(c.fmt).get("link"))

    def test_edits_in_and_around_links(self):
        cases = [("Example", "Sample", "Sample Portal"), ("Portal", "Hub", "Example Hub"),
                 ("Portal)", "Portal]", "Example Portal"), ("the Example", "our Example", "Example Portal")]
        for form, make in self.FORMS.items():
            for find, replace, linked in cases:
                with self.subTest(form=form, find=find):
                    doc = make()
                    result, red = edit(doc, [{"find": find, "replace": replace}])
                    self.assertEqual(result.refused, [])
                    self.assertEqual(self.linked(red), linked)
                    self.assertEqual(honest(doc, red, result.intended), [])


if __name__ == "__main__":
    unittest.main()
