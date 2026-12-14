"""The independent reader: what a document says once its tracked changes are accepted, rejected or kept."""
import unittest

from helpers import AI, NOW, Package, dele, docx, field, ins, link_run, p, para, r, views

URL = "https://portal.example.com/terms"


class Whitespace(unittest.TestCase):
    """Word's rule, measured with Word 16: without xml:space="preserve" the ends of a text
    node are dropped; tabs and line breaks inside it show as spaces."""

    def test_unpreserved_ends_are_dropped(self):
        doc = docx(para('<w:r><w:t> lead</w:t></w:r>', '<w:r><w:t>trail </w:t></w:r>', '<w:r><w:t>in   side</w:t></w:r>'))
        self.assertEqual(views.texts(Package(doc))["body"], ["leadtrailin   side"])

    def test_preserved_spaces_stay(self):
        doc = docx(para(r(" a "), r(" b")))
        self.assertEqual(views.texts(Package(doc))["body"], [" a  b"])


class Views(unittest.TestCase):
    def setUp(self):
        self.doc = docx(para(r("Pay within "), ins(r("forty-five ")), dele("thirty "), r("days.")))

    def test_accept_and_reject(self):
        pkg = Package(self.doc)
        self.assertEqual(views.texts(pkg, views.accept_all)["body"], ["Pay within forty-five days."])
        self.assertEqual(views.texts(pkg, views.reject_all)["body"], ["Pay within thirty days."])

    def test_markup(self):
        story = views.stories(Package(self.doc))["body"]
        self.assertEqual(views.markup(story.view(views.keep_all)), ["Pay within {++forty-five ++}{--thirty --}days."])

    def test_deleted_paragraph_mark_merges_paragraphs_on_accept(self):
        mark = f'<w:rPr><w:del w:id="9" w:author="{AI}" w:date="{NOW}"/></w:rPr>'
        doc = docx(para(r("First"), ppr=mark) + p("second"))
        pkg = Package(doc)
        self.assertEqual(views.texts(pkg, views.accept_all)["body"], ["Firstsecond"])
        self.assertEqual(views.texts(pkg, views.reject_all)["body"], ["First", "second"])

    def test_stories(self):
        doc = docx(p("Body"), header=p("Head"), footer=p("Foot"),
                   footnotes={1: p("A note")})
        keys = set(views.stories(Package(doc)))
        self.assertTrue({"body", "header (section 1)", "footer (section 1)", "footnote 1"} <= keys, keys)


class Links(unittest.TestCase):
    def link_of(self, doc):
        para_ = views.stories(Package(doc))["body"].view(views.accept_all)[0]
        return {dict(c.fmt).get("link", "") for c in para_.chars if c.ch in "Portal"}

    def test_both_ways_of_storing_a_link_read_the_same(self):
        a = docx(para(r("See "), f'<w:hyperlink r:id="rIdL">{link_run("Portal")}</w:hyperlink>'), links={"rIdL": URL})
        b = docx(para(r("See "), field(f'HYPERLINK "{URL}"', link_run("Portal"))))
        c = docx(para(r("See "), f'<w:fldSimple w:instr=" HYPERLINK &quot;{URL}&quot; ">{link_run("Portal")}</w:fldSimple>'))
        self.assertEqual(self.link_of(a), {URL})
        self.assertEqual(self.link_of(b), {URL})
        self.assertEqual(self.link_of(c), {URL})

    def test_anchor_links(self):
        doc = docx(para(field('HYPERLINK \\l "_Ref1"', link_run("Portal"))))
        self.assertEqual(self.link_of(doc), {"#_Ref1"})

    def test_hyperlink_target(self):
        self.assertEqual(views.hyperlink_target('HYPERLINK "https://a.example/x" \\o "tip"'), "https://a.example/x")
        self.assertEqual(views.hyperlink_target("HYPERLINK https://a.example/y"), "https://a.example/y")
        self.assertEqual(views.hyperlink_target('HYPERLINK "doc.docx" \\l "part2"'), "doc.docx#part2")
        self.assertEqual(views.hyperlink_target("REF _Ref1 \\h"), "")


class Fields(unittest.TestCase):
    def test_codes_are_recorded_and_results_read(self):
        doc = docx(para(r("Section "), field("REF _Ref1 \\h", r("4.2")), r(" applies.")))
        story = views.stories(Package(doc))["body"]
        para_ = story.view(views.accept_all)[0]
        self.assertEqual(para_.text, "Section 4.2 applies.")
        self.assertEqual(para_.codes, ["REF _Ref1 \\h"])


if __name__ == "__main__":
    unittest.main()
