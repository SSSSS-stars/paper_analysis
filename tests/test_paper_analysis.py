import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from paper_analysis import Paper, extract_timeline_events, run, summarize_paper, write_xlsx


class PaperAnalysisTests(unittest.TestCase):
    def test_extract_timeline_events_detects_day_and_matrix_change(self) -> None:
        paper = Paper(
            accession="GSE1",
            title="Test",
            source="",
            year="",
            doi="",
            pmid="",
            pmcid="",
            abstract="",
            fulltext="Day 0, cells were plated on Matrigel. On day 7, medium was replaced with RPMI+B27.",
        )
        events = extract_timeline_events(paper)
        self.assertGreaterEqual(len(events), 2)
        self.assertIn("0", events[0]["day"])
        self.assertIn(events[0]["event_type"], ("matrix_or_feeder", "media_change", "culture_step"))

    def test_summarize_paper_limits_size(self) -> None:
        paper = Paper(
            accession="GSE1",
            title="Title",
            source="",
            year="",
            doi="",
            pmid="",
            pmcid="",
            abstract="A. B. C.",
            fulltext="",
        )
        summary = summarize_paper(paper, [])
        self.assertLessEqual(len(summary), 1200)
        self.assertTrue(summary)

    def test_write_xlsx_creates_expected_files(self) -> None:
        with TemporaryDirectory() as tmp:
            output = Path(tmp) / "result.xlsx"
            write_xlsx(output, [["h1"], ["v1"]], [["h2"], ["v2"]])
            self.assertTrue(output.exists())
            with ZipFile(output) as zf:
                names = set(zf.namelist())
            self.assertIn("xl/worksheets/sheet1.xml", names)
            self.assertIn("xl/worksheets/sheet2.xml", names)

    def test_run_outputs_excel_even_without_remote_data(self) -> None:
        with TemporaryDirectory() as tmp:
            with patch("paper_analysis.search_papers", return_value=[]):
                output = run(["GSE0"], Path(tmp))
            self.assertTrue(output.exists())


if __name__ == "__main__":
    unittest.main()
