"""Offline tests for scripts/verify_refs.py. Run: python -m unittest discover -s tests"""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import verify_refs as v  # noqa: E402

BAKKER_LINE = ("Bakker, A. B., & Demerouti, E. (2007). The Job Demands-Resources model: State of the art. "
               "Journal of Managerial Psychology, 22(3), 309–328. https://doi.org/10.1108/02683940710733115")

# Canned CrossRef "message" objects, trimmed to the fields the script reads.
BAKKER = {"DOI": "10.1108/02683940710733115", "type": "journal-article",
          "title": ["The Job Demands‐Resources model: state of the art"],
          "author": [{"given": "Arnold B.", "family": "Bakker"}, {"given": "Evangelia", "family": "Demerouti"}],
          "container-title": ["Journal of Managerial Psychology"], "volume": "22", "issue": "3", "page": "309-328",
          "published-print": {"date-parts": [[2007, 4, 3]]}}
LIN = {"DOI": "10.1037/apl0000392", "type": "journal-article",
       "title": ["Doing good, feeling good? The roles of helping motivation and citizenship pressure"],
       "author": [{"given": "Kai Jin", "family": "Lin"}, {"given": "Krishna", "family": "Savani"},
                  {"given": "Remus", "family": "Ilies"}],
       "container-title": ["Journal of Applied Psychology"], "volume": "104", "issue": "8", "page": "1020-1035",
       "issued": {"date-parts": [[2019, 8]]}}


class FakeLookup(v.Lookup):
    """Answers from (url fragment, response) pairs. The response "fail" simulates an unreachable service."""

    def __init__(self, responses):
        super().__init__(pause=0)
        self.responses = responses

    def get_json(self, service, url, headers=None):
        for fragment, response in self.responses:
            if fragment in url:
                if response == "fail":
                    self.failed.add(service)
                    return None
                return response
        return None


class ParseTests(unittest.TestCase):
    def test_fields(self):
        e = v.parse_entry(BAKKER_LINE, 3)
        self.assertEqual(e.surnames, ["Bakker", "Demerouti"])
        self.assertEqual((e.year, e.title), (2007, "The Job Demands-Resources model: State of the art"))
        self.assertEqual((e.journal, e.volume, e.issue, e.pages), ("Journal of Managerial Psychology", "22", "3", "309–328"))
        self.assertEqual(e.doi, "10.1108/02683940710733115")

    def test_suffix_and_non_ascii_names(self):
        e = v.parse_entry("Kabakcı, Ö., McFowland, E., III, & Mollick, E. (2024). A title. Nature, 1(2), 3–4.")
        self.assertEqual(e.surnames, ["Kabakcı", "McFowland", "Mollick"])

    def test_title_with_question_mark_and_article_number(self):
        e = v.parse_entry("Lin, K. J. (2019). Doing good, feeling good? The roles of helping. "
                          "Proceedings of the National Academy of Sciences, 122(26), e2422633122.")
        self.assertEqual(e.title, "Doing good, feeling good? The roles of helping")
        self.assertEqual((e.journal, e.pages), ("Proceedings of the National Academy of Sciences", "e2422633122"))

    def test_text_list(self):
        lines = [("References", False), ("", False), ("1. Smith, J. (2020). A title. Journal, 1(2), 3–4.", False),
                 ("- Doe, J. (n.d.). Another title. Some Press.", False), ("A note without a year", False)]
        refs = v.extract_references(lines)
        self.assertEqual([no for no, _ in refs], [3, 4, 5])
        self.assertTrue(refs[0][1].startswith("Smith"))
        undated = v.parse_entry(refs[1][1])
        self.assertEqual((undated.year, undated.year_label), (None, "n.d."))
        self.assertIsNone(v.parse_entry(refs[2][1]))

    def test_docx_manuscript(self):
        def para(text, style=""):
            ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
            runs = "".join(f'<w:r><w:t xml:space="preserve">{t}</w:t></w:r>' for t in text)
            return f"<w:p>{ppr}{runs}</w:p>"
        body = (para(["Smith (2020) found this."]) + para(["References"], "Heading1")
                + para(["Smith, J. (2020). A title. ", "Journal, 1(2), 3–4."]) + para(["Appendix"], "Heading1")
                + para(["Table (2021)"]))
        xml = ('<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/'
               f'wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>')
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "paper.docx"
            with zipfile.ZipFile(path, "w") as z:
                z.writestr("word/document.xml", xml)
            refs = v.extract_references(v.read_paragraphs(path))
        self.assertEqual(refs, [(3, "Smith, J. (2020). A title. Journal, 1(2), 3–4.")])


class CompareTests(unittest.TestCase):
    def test_match(self):
        fixes, notes = v.compare(v.parse_entry(BAKKER_LINE), v.record_from_crossref(BAKKER))
        self.assertEqual((fixes, notes), ({}, []))

    def test_year_lag_is_a_note_not_an_error(self):
        fixes, notes = v.compare(v.parse_entry(BAKKER_LINE.replace("2007", "2008")), v.record_from_crossref(BAKKER))
        self.assertEqual(fixes, {})
        self.assertIn("2007", notes[0])

    def test_wrong_author_year_and_pages(self):
        line = BAKKER_LINE.replace("Demerouti, E.", "Smith, E.").replace("2007", "2004").replace("309–328", "309–330")
        fixes, _ = v.compare(v.parse_entry(line), v.record_from_crossref(BAKKER))
        self.assertEqual(set(fixes), {"authors", "year_label", "pages"})
        self.assertEqual(fixes["authors"], "Bakker, A. B., & Demerouti, E.")

    def test_start_page_only_record_is_not_an_error(self):
        fixes, _ = v.compare(v.parse_entry(BAKKER_LINE), v.record_from_crossref({**BAKKER, "page": "309"}))
        self.assertEqual(fixes, {})

    def test_author_list_over_20(self):
        names = v.format_authors([(f"Name{i}", "Ann") for i in range(1, 23)])
        self.assertTrue(names.endswith("Name19, A., . . . Name22, A."))
        self.assertNotIn("&", names)


class VerifyTests(unittest.TestCase):
    def test_verified_entry_is_apa(self):
        res = v.verify(v.parse_entry(BAKKER_LINE), FakeLookup([("crossref.org/works/10.1108", {"message": BAKKER})]))
        self.assertEqual(res.bucket, "verified")
        parts = v.apa_parts(res.entry, res.fixes)
        self.assertEqual(parts["italic"], "Journal of Managerial Psychology, 22")
        self.assertEqual(parts["post"], "(3), 309–328. https://doi.org/10.1108/02683940710733115")

    def test_wrong_details_are_corrected(self):
        line = BAKKER_LINE.replace("Journal of Managerial Psychology, 22(3)", "Work & Stress, 13(2)")
        res = v.verify(v.parse_entry(line), FakeLookup([("crossref.org/works/10.1108", {"message": BAKKER})]))
        self.assertEqual(res.bucket, "corrections")
        self.assertEqual(set(res.fixes), {"journal", "volume", "issue"})
        self.assertEqual(v.apa_parts(res.entry, res.fixes)["italic"], "Journal of Managerial Psychology, 22")

    def test_doi_of_another_paper_is_not_found(self):
        line = ("Okafor, N., & Lindqvist, H. (2019). Generative AI and informal workplace learning. "
                "Journal of Applied Psychology, 104(8), 1020–1035. https://doi.org/10.1037/apl0000392")
        res = v.verify(v.parse_entry(line), FakeLookup([("crossref.org/works/10.1037", {"message": LIN})]))
        self.assertEqual(res.bucket, "unresolved")
        self.assertIn("belongs to a different work: Lin, K. J., Savani, K., & Ilies, R. (2019)", res.notes[0])
        self.assertEqual(v.docx_data([res])["unresolved"][0]["italic"], "Journal of Applied Psychology, 104")

    def test_unreachable_service_is_not_called_fabricated(self):
        res = v.verify(v.parse_entry(BAKKER_LINE), FakeLookup([("crossref.org", "fail")]))
        self.assertEqual(res.bucket, "unresolved")
        self.assertIn("CrossRef could not be reached", res.notes[-1])

    def test_email_goes_nowhere_unless_given(self):
        self.assertNotIn("mailto", v.Lookup().crossref_agent)
        self.assertIn("mailto:someone@example.org", v.Lookup("someone@example.org").crossref_agent)


if __name__ == "__main__":
    unittest.main()
