#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import re
import urllib.parse
import urllib.request
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile


EUROPE_PMC_SEARCH = (
    "https://www.ebi.ac.uk/europepmc/webservices/rest/search?query={query}&format=json&pageSize=25"
)
EUROPE_PMC_FULLTEXT = "https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML"

DAY_PATTERN = re.compile(r"\b(?:day|d)\s*-?\s*(\d+)\b", re.IGNORECASE)
PROTOCOL_KEYWORDS = (
    "feeder",
    "matrix",
    "matrigel",
    "laminin",
    "vitronectin",
    "medium",
    "media",
    "culture",
    "differentiat",
    "organoid",
    "supplement",
    "add",
    "switch",
    "replace",
)


@dataclass
class Paper:
    accession: str
    title: str
    source: str
    year: str
    doi: str
    pmid: str
    pmcid: str
    abstract: str
    fulltext: str

    @property
    def text(self) -> str:
        return "\n\n".join(part for part in (self.abstract, self.fulltext) if part).strip()


def fetch_json(url: str) -> dict:
    with urllib.request.urlopen(url, timeout=30) as response:
        return json.loads(response.read().decode("utf-8", errors="ignore"))


def fetch_text(url: str) -> str:
    with urllib.request.urlopen(url, timeout=30) as response:
        return response.read().decode("utf-8", errors="ignore")


def html_to_text(raw: str) -> str:
    text = re.sub(r"<[^>]+>", " ", raw)
    return re.sub(r"\s+", " ", text).strip()


def search_papers(accession: str) -> list[Paper]:
    query = urllib.parse.quote(accession)
    try:
        data = fetch_json(EUROPE_PMC_SEARCH.format(query=query))
    except Exception:
        return []
    results = data.get("resultList", {}).get("result", [])
    papers: list[Paper] = []
    for item in results:
        paper = Paper(
            accession=accession,
            title=item.get("title", "").strip(),
            source=item.get("journalTitle", "").strip(),
            year=str(item.get("pubYear", "") or ""),
            doi=item.get("doi", "").strip(),
            pmid=item.get("pmid", "").strip(),
            pmcid=item.get("pmcid", "").strip(),
            abstract=item.get("abstractText", "").strip(),
            fulltext="",
        )
        if paper.pmcid:
            try:
                xml = fetch_text(EUROPE_PMC_FULLTEXT.format(pmcid=paper.pmcid))
                paper.fulltext = html_to_text(xml)
            except Exception:
                paper.fulltext = ""
        papers.append(paper)
    return papers


def split_sentences(text: str) -> list[str]:
    if not text:
        return []
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+", text) if s.strip()]


def extract_timeline_events(paper: Paper) -> list[dict]:
    events: list[dict] = []
    for sentence in split_sentences(paper.text):
        lower = sentence.lower()
        has_keyword = any(keyword in lower for keyword in PROTOCOL_KEYWORDS)
        day_matches = DAY_PATTERN.findall(sentence)
        if not has_keyword and not day_matches:
            continue
        day = ", ".join(day_matches) if day_matches else ""
        if "feeder" in lower or "matrix" in lower or "matrigel" in lower or "laminin" in lower or "vitronectin" in lower:
            event_type = "matrix_or_feeder"
        elif "medium" in lower or "media" in lower or "supplement" in lower:
            event_type = "media_change"
        else:
            event_type = "culture_step"
        events.append(
            {
                "accession": paper.accession,
                "title": paper.title,
                "day": day,
                "event_type": event_type,
                "details": sentence,
            }
        )
    return events


def summarize_paper(paper: Paper, events: list[dict]) -> str:
    abstract_sentences = split_sentences(paper.abstract)[:2]
    event_sentences = [event["details"] for event in events[:3]]
    parts = abstract_sentences + event_sentences
    if not parts and paper.title:
        parts = [paper.title]
    return " ".join(parts)[:1200]


def safe_filename(name: str) -> str:
    return re.sub(r"[^a-zA-Z0-9._-]+", "_", name).strip("_") or "paper"


def write_text_artifacts(papers: Iterable[Paper], output_dir: Path) -> None:
    papers_dir = output_dir / "papers"
    papers_dir.mkdir(parents=True, exist_ok=True)
    for index, paper in enumerate(papers, start=1):
        base = safe_filename(f"{paper.accession}_{index}_{paper.title[:80]}")
        (papers_dir / f"{base}.txt").write_text(paper.text or paper.abstract or paper.title, encoding="utf-8")


def col_name(index: int) -> str:
    name = ""
    while index > 0:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def sheet_xml(rows: list[list[str]]) -> str:
    body: list[str] = []
    for r_idx, row in enumerate(rows, start=1):
        cells: list[str] = []
        for c_idx, value in enumerate(row, start=1):
            if value is None:
                value = ""
            ref = f"{col_name(c_idx)}{r_idx}"
            cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>')
        body.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<sheetData>{''.join(body)}</sheetData></worksheet>"
    )


def write_xlsx(path: Path, summary_rows: list[list[str]], timeline_rows: list[list[str]]) -> None:
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    wb = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="Summary" sheetId="1" r:id="rId1"/>
<sheet name="Timeline" sheetId="2" r:id="rId2"/>
</sheets>
</workbook>"""
    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="1"><xf xfId="0"/></cellXfs>
</styleSheet>"""
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml(summary_rows))
        zf.writestr("xl/worksheets/sheet2.xml", sheet_xml(timeline_rows))


def run(accessions: list[str], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    all_papers: list[Paper] = []
    timeline_rows = [["accession", "paper_title", "day", "event_type", "details"]]
    summary_rows = [["accession", "paper_title", "year", "journal", "doi", "pmid", "pmcid", "summary"]]

    for accession in accessions:
        papers = search_papers(accession)
        if not papers:
            summary_rows.append([accession, "", "", "", "", "", "", "論文を取得できませんでした（ネットワークまたは該当データなし）"])
        all_papers.extend(papers)
        for paper in papers:
            events = extract_timeline_events(paper)
            summary_rows.append(
                [
                    paper.accession,
                    paper.title,
                    paper.year,
                    paper.source,
                    paper.doi,
                    paper.pmid,
                    paper.pmcid,
                    summarize_paper(paper, events),
                ]
            )
            for event in events:
                timeline_rows.append(
                    [
                        event["accession"],
                        event["title"],
                        event["day"],
                        event["event_type"],
                        event["details"],
                    ]
                )

    write_text_artifacts(all_papers, output_dir)
    output_file = output_dir / f"paper_protocol_analysis_{datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')}.xlsx"
    write_xlsx(output_file, summary_rows, timeline_rows)
    return output_file


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="PRJNA/GSE accession から論文情報を取得し、培養プロトコル要素を抽出して Excel に出力します。"
    )
    parser.add_argument("--accessions", nargs="+", required=True, help="例: PRJNA123456 GSE123456")
    parser.add_argument("--output-dir", default="output", help="出力先ディレクトリ")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    output = run(args.accessions, Path(args.output_dir))
    print(f"Excel 出力: {output}")


if __name__ == "__main__":
    main()
