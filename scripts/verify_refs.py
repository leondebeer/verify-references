#!/usr/bin/env python3
"""Check an APA 7 reference list against CrossRef, OpenAlex and Semantic Scholar.

Standard library only. No API keys needed.

Usage:
    python verify_refs.py REFERENCES [--out DIR] [--email ADDRESS]

REFERENCES is a .txt or .md file with one reference per line, or a .docx
manuscript (the paragraphs after its References heading are used).
Writes DIR/report.md and DIR/docx_data.json (default DIR: verify-references-output).

Optional environment variables:
    VERIFY_REFERENCES_EMAIL  contact email sent to CrossRef only (same as --email)
    OPENALEX_API_KEY         free OpenAlex key for a larger daily budget
    S2_API_KEY               Semantic Scholar key for a higher rate limit
"""
from __future__ import annotations

import argparse
import html
import http.client
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree

# ---------- Reading the input ----------

HEADINGS = {"references", "reference list", "bibliography", "works cited", "literature cited"}
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_BULLET_RE = re.compile(r"^\s*(?:[-*•]\s+|\d{1,3}[.)]\s+|\[\d{1,3}\]\s*)")


def read_paragraphs(path: Path) -> list[tuple[str, bool]]:
    """Return (text, is_heading) for every paragraph (.docx) or line (.txt, .md)."""
    if path.suffix.lower() == ".docx":
        with zipfile.ZipFile(path) as z:
            root = ElementTree.fromstring(z.read("word/document.xml"))
        out = []
        for p in root.iter(f"{_W}p"):
            text = "".join(t.text or "" for t in p.iter(f"{_W}t"))
            style = p.find(f"{_W}pPr/{_W}pStyle")
            name = style.get(f"{_W}val", "") if style is not None else ""
            out.append((text, name.lower().startswith(("heading", "title"))))
        return out
    return [(line, line.lstrip().startswith("#")) for line in path.read_text(encoding="utf-8-sig").splitlines()]


def extract_references(paragraphs: list[tuple[str, bool]]) -> list[tuple[int, str]]:
    """Keep what follows the last References heading (everything if there is none),
    up to the next heading. Returns (line number, text) with bullets and numbering removed."""
    start = 0
    for i, (text, _) in enumerate(paragraphs):
        if re.sub(r"[#*_:\s]+", " ", text).strip().lower() in HEADINGS:
            start = i + 1
    out = []
    for no, (text, is_heading) in enumerate(paragraphs[start:], start + 1):
        if is_heading and start:
            break
        text = _BULLET_RE.sub("", text.replace("*", "")).strip()
        if text:
            out.append((no, text))
    return out


# ---------- Parsing one APA reference ----------

_DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>]+)", re.I)
_YEAR_RE = re.compile(r"\((\d{4})([a-z]?)(?:,[^)]*)?\)|\((n\.\s?d\.|in press)\)", re.I)
# "Surname, I. I." pairs. Needs the initials' periods, so a suffix such as "III" is not read as a surname.
_SURNAME_RE = re.compile(
    r"((?:[^\W\d_][\w'’-]*\s){0,3}[^\W\d_][\w'’-]*)\s*,\s*(?:[^\W\d_]\.(?:\s?-\s?[^\W\d_]\.)?\s?){1,4}")
_PAGES = r"(?:[Aa]rticle\s+)?[A-Za-z]?\d+(?:\s*[–—-]\s*[A-Za-z]?\d+)?"
_TAIL_RE = re.compile(
    rf"^(?P<journal>(?:(?!\.\s)[^?!])+?),\s*(?P<volume>\d+)\s*(?:\((?P<issue>[^)]+)\))?"
    rf"(?:\s*,\s*(?P<pages>{_PAGES}))?$")


@dataclass
class Entry:
    line_no: int
    raw: str
    authors: str = ""          # author text as written
    surnames: list[str] = field(default_factory=list)
    year: int | None = None
    year_label: str = ""       # "2020", "2020a", "n.d."
    title: str = ""
    journal: str | None = None
    volume: str | None = None
    issue: str | None = None
    pages: str | None = None
    doi: str | None = None


def parse_entry(raw: str, line_no: int = 0) -> Entry | None:
    """Split an APA reference into fields. None if it has no (year)."""
    ym = _YEAR_RE.search(raw)
    if not ym:
        return None
    e = Entry(line_no, raw)
    if ym.group(1):
        e.year, e.year_label = int(ym.group(1)), ym.group(1) + ym.group(2)
    else:
        e.year_label = ym.group(3)
    doi = _DOI_RE.search(raw)
    e.doi = doi.group(1).rstrip(".,);") if doi else None
    text = re.sub(r"\s*(?:https?://(?:dx\.)?doi\.org/|doi:\s*|(?=10\.\d{4,9}/))\S+", "", raw, flags=re.I).rstrip(" .,")
    e.authors = text[:ym.start()].strip()
    e.surnames = [m.group(1) for m in _SURNAME_RE.finditer(e.authors)]
    e.title, rest = _split_title(text[ym.end():].lstrip(" ."))
    m = _TAIL_RE.match(rest.rstrip(" .,"))
    if m:
        e.journal, e.volume, e.issue, e.pages = m["journal"].strip(), m["volume"], m["issue"], m["pages"]
    elif rest:
        e.journal = rest.rstrip(" .,")
    return e


def _split_title(s: str) -> tuple[str, str]:
    """Title ends at the first . ? or ! whose remainder reads as "Journal, volume(issue), pages"."""
    cuts = list(re.finditer(r"[.?!]\s+", s))
    for m in cuts:
        if _TAIL_RE.match(s[m.end():].rstrip(" .,")):
            break
    else:
        m = cuts[0] if cuts else None
    if m is None:
        return s.rstrip(".").strip(), ""
    keep = s[m.start()] in "?!"
    return s[:m.start() + keep].strip(), s[m.end():]


# ---------- Matching helpers ----------

_STOPWORDS = {"the", "a", "an", "and", "or", "of", "in", "on", "for", "to", "with", "from", "by", "is", "are", "as", "at"}
_FOLD = str.maketrans({"ı": "i", "ø": "o", "Ø": "O", "ł": "l", "Ł": "L", "đ": "d", "’": "'", "‘": "'", "‐": "-", "‑": "-", "–": "-"})


def _fold(s: str) -> str:
    """Lowercase, strip accents and unify apostrophes and hyphens."""
    s = unicodedata.normalize("NFKD", html.unescape(s))
    return "".join(c for c in s if not unicodedata.combining(c)).translate(_FOLD).casefold()


def _tokens(s: str) -> set[str]:
    s = re.sub(r"<[^>]+>", " ", s or "")
    return {w for w in re.findall(r"[\w'-]+", _fold(s)) if w not in _STOPWORDS and len(w) > 1}


def _overlap_one_way(target: set[str], other: set[str]) -> float:
    if not target:
        return 0.0
    hits = sum(1 for t in target if t in other or any(len(t) >= 5 and (t in o or o in t) for o in other))
    return hits / len(target)


def _overlap(a: set[str], b: set[str]) -> float:
    """Symmetric overlap, so a short database title still matches a longer cited title."""
    return max(_overlap_one_way(a, b), _overlap_one_way(b, a))


def _has_surname(surname: str, names: list[str]) -> bool:
    """Whole-word match, so "Smith" does not match "Nowell-Smith"."""
    pat = re.compile(rf"(?<![\w'-]){re.escape(_fold(surname))}(?![\w'-])")
    return any(pat.search(_fold(n)) for n in names)


def _page_parts(p: str) -> list[str]:
    return [x.lower() for x in re.split(r"\s*[–—-]\s*", re.sub(r"(?i)^article\s+", "", p.strip()))]


def _pages_differ(a: str, b: str) -> bool:
    """Compare start pages, and end pages when both have one."""
    pa, pb = _page_parts(a), _page_parts(b)
    return pa[0] != pb[0] or (len(pa) > 1 and len(pb) > 1 and pa[1] != pb[1])


# ---------- Database records ----------

@dataclass
class Record:
    source: str                     # "CrossRef", "OpenAlex" or "Semantic Scholar"
    title: str
    authors: list[tuple[str, str]]  # (family, given)
    year: int | None
    journal: str | None
    doi: str | None
    volume: str | None = None       # volume, issue and pages come from CrossRef only
    issue: str | None = None
    pages: str | None = None
    kind: str = ""                  # CrossRef work type, e.g. "journal-article"

    def names(self) -> list[str]:
        return [f"{given} {family}".strip() for family, given in self.authors]


def _clean(s: str | None) -> str:
    return " ".join(re.sub(r"<[^>]+>", "", html.unescape(s or "")).split())


def _bare_doi(doi: str | None) -> str | None:
    return re.sub(r"(?i)^https?://(dx\.)?doi\.org/", "", doi).strip() if doi else None


def _split_name(name: str) -> tuple[str, str]:
    # ponytail: last word is the surname, so "Leon de Beer" becomes "Beer". Only OpenAlex and
    # Semantic Scholar need this, CrossRef gives family names separately.
    parts = name.split()
    if len(parts) > 2 and parts[-1].rstrip(".").lower() in {"jr", "sr", "ii", "iii", "iv"}:
        parts = parts[:-1]
    return (parts[-1], " ".join(parts[:-1])) if parts else ("", "")


def record_from_crossref(m: dict) -> Record:
    title = _clean((m.get("title") or [""])[0])
    subtitle = _clean((m.get("subtitle") or [""])[0])
    if subtitle and _fold(subtitle) not in _fold(title):
        title = f"{title}: {subtitle}"
    year = None
    for key in ("published-print", "issued"):  # APA uses the issue year once an article is in an issue
        parts = (m.get(key) or {}).get("date-parts") or [[None]]
        if parts[0] and parts[0][0]:
            year = int(parts[0][0])
            break
    authors = [(a.get("family") or a.get("name") or "", a.get("given") or "") for a in m.get("author") or []]
    return Record("CrossRef", title, authors, year, _clean((m.get("container-title") or [""])[0]) or None,
                  m.get("DOI"), m.get("volume"), m.get("issue"), m.get("page") or m.get("article-number"),
                  m.get("type") or "")


def record_from_openalex(w: dict) -> Record:
    source = (w.get("primary_location") or {}).get("source") or {}
    names = [(a.get("author") or {}).get("display_name") for a in w.get("authorships") or []]
    return Record("OpenAlex", _clean(w.get("title") or w.get("display_name")), [_split_name(n) for n in names if n],
                  w.get("publication_year"), source.get("display_name"), _bare_doi(w.get("doi")))


def record_from_s2(p: dict) -> Record:
    names = [a.get("name") for a in p.get("authors") or []]
    return Record("Semantic Scholar", _clean(p.get("title")), [_split_name(n) for n in names if n],
                  p.get("year"), p.get("venue") or None, _bare_doi((p.get("externalIds") or {}).get("DOI")))


# ---------- Lookups ----------

CROSSREF = "https://api.crossref.org/works"
OPENALEX = "https://api.openalex.org/works"
S2 = "https://api.semanticscholar.org/graph/v1/paper/DOI:"
AGENT = "verify-references/0.1"


class Lookup:
    """Queries the three databases. `failed` names the services that could not be reached
    since it was last cleared, so a network problem is not reported as a missing reference."""

    def __init__(self, email: str | None = None, pause: float = 1.0):
        self.crossref_agent = f"{AGENT} (mailto:{email})" if email else AGENT  # the email goes to CrossRef only
        self.openalex_key = os.environ.get("OPENALEX_API_KEY")
        self.s2_key = os.environ.get("S2_API_KEY")
        self.pause = pause
        self.failed: set[str] = set()

    def get_json(self, service: str, url: str, headers: dict | None = None) -> dict | None:
        """GET a JSON document. Retries rate limits, server errors and timeouts.
        Returns None when there is no record or the service failed (then noted in `failed`)."""
        req = urllib.request.Request(url, headers={"User-Agent": AGENT, **(headers or {})})
        for attempt in range(3):
            try:
                with urllib.request.urlopen(req, timeout=20) as r:
                    return json.load(r)
            except urllib.error.HTTPError as err:
                if err.code in (400, 404, 410):
                    return None
                if err.code in (401, 403):
                    break
            except (OSError, ValueError, http.client.HTTPException):
                pass
            if attempt < 2:
                time.sleep(self.pause * (attempt + 1))
        self.failed.add(service)
        return None

    def crossref_doi(self, doi: str) -> Record | None:
        m = self.get_json("CrossRef", f"{CROSSREF}/{urllib.parse.quote(doi, safe='/')}", {"User-Agent": self.crossref_agent})
        return record_from_crossref(m["message"]) if m and "message" in m else None

    def crossref_search(self, title: str, surname: str, year: int | None) -> list[Record]:
        q = {"query.bibliographic": title, "rows": 5}
        if surname:
            q["query.author"] = surname
        if year:
            q["filter"] = f"from-pub-date:{year - 1},until-pub-date:{year + 1}"
        m = self.get_json("CrossRef", f"{CROSSREF}?{urllib.parse.urlencode(q)}", {"User-Agent": self.crossref_agent})
        return [record_from_crossref(i) for i in ((m or {}).get("message") or {}).get("items", [])]

    def openalex_doi(self, doi: str) -> Record | None:
        q = f"?{urllib.parse.urlencode({'api_key': self.openalex_key})}" if self.openalex_key else ""
        w = self.get_json("OpenAlex", f"{OPENALEX}/doi:{urllib.parse.quote(doi, safe='/')}{q}")
        return record_from_openalex(w) if w else None

    def openalex_search(self, title: str, year: int | None) -> list[Record]:
        q = {"search": " ".join(re.sub(r"[^\w\s-]", " ", title).split()), "per-page": 5}
        if year:
            q["filter"] = f"publication_year:{year - 1}-{year + 1}"
        if self.openalex_key:
            q["api_key"] = self.openalex_key
        w = self.get_json("OpenAlex", f"{OPENALEX}?{urllib.parse.urlencode(q)}")
        return [record_from_openalex(x) for x in (w or {}).get("results", [])]

    def s2_doi(self, doi: str) -> Record | None:
        url = f"{S2}{urllib.parse.quote(doi, safe='/')}?fields=title,year,venue,authors,externalIds"
        p = self.get_json("Semantic Scholar", url, {"x-api-key": self.s2_key} if self.s2_key else None)
        return record_from_s2(p) if p else None


# ---------- Verification ----------

LABELS = {"authors": "Authors", "year_label": "Year", "journal": "Journal", "volume": "Volume",
          "issue": "Issue", "pages": "Pages", "doi": "DOI"}


@dataclass
class Result:
    entry: Entry
    record: Record | None = None
    fixes: dict[str, str] = field(default_factory=dict)  # Entry field -> value from the CrossRef record
    notes: list[str] = field(default_factory=list)       # judgment calls, or why nothing was found
    how: str = ""                                          # how the record was found

    @property
    def bucket(self) -> str:
        if self.record is None:
            return "unresolved"
        return "corrections" if self.fixes else "style_notes" if self.notes else "verified"


def _same_work(e: Entry, r: Record) -> bool:
    if e.title and r.title:
        return _overlap(_tokens(e.title), _tokens(r.title)) >= 0.5
    return not e.surnames or _has_surname(e.surnames[0], r.names())


def _plausible(e: Entry, r: Record) -> bool:
    """A search hit needs the same title, the year within two, the first author, and must not be a peer review."""
    if r.kind in ("peer-review", "component") or (e.volume and r.kind == "posted-content"):
        return False
    if e.year and r.year and abs(e.year - r.year) > 2:
        return False
    return _same_work(e, r) and (not e.surnames or _has_surname(e.surnames[0], r.names()))


def _looks_like_book(e: Entry) -> bool:
    if e.doi or e.volume or e.pages:
        return False
    publisher = ("press", "forlag", "publishers", "publishing", "springer", "guilford", "sage", "plenum",
                 "wiley", "elsevier", "routledge", "cambridge", "oxford", "academic", "proceedings")
    return not e.journal or any(p in e.journal.lower() for p in publisher)


def compare(e: Entry, r: Record) -> tuple[dict[str, str], list[str]]:
    """Return ({field: record value} for real errors, [notes for the user's judgment])."""
    fixes: dict[str, str] = {}
    notes: list[str] = []
    if e.title and r.title and _overlap(_tokens(e.title), _tokens(r.title)) < 1:
        notes.append(f'The title wording differs from {r.source}: "{r.title}".')
    if e.year and r.year and e.year != r.year:
        if abs(e.year - r.year) == 1:
            notes.append(f"{r.source} gives {r.year}, the list gives {e.year}. Online and print years often "
                         f"differ by one, and APA 7 uses the year of the version you read.")
        else:
            fixes["year_label"] = str(r.year)
    names = r.names()
    if e.surnames and names:
        missing = [s for s in e.surnames if not _has_surname(s, names)]
        if missing or len(e.surnames) < len(names) <= 20:
            fixes["authors"] = format_authors(r.authors)
    if e.journal and r.journal and _overlap(_tokens(e.journal), _tokens(r.journal)) < 0.5:
        fixes["journal"] = r.journal
    if e.volume and r.volume and e.volume != r.volume:
        fixes["volume"] = r.volume
    if e.issue and r.issue and _fold(e.issue) != _fold(r.issue):
        fixes["issue"] = r.issue
    if e.pages and r.pages and _pages_differ(e.pages, r.pages):
        fixes["pages"] = r.pages
    if r.doi and (not e.doi or _fold(e.doi) != _fold(r.doi)):
        fixes["doi"] = r.doi
    if r.source != "CrossRef":  # other sources are less complete, so they suggest rather than correct
        notes += [f"{r.source} lists {LABELS[k].lower() if k != 'doi' else 'the DOI'} as {_end(v)} "
                  f"Check it before changing the entry." for k, v in fixes.items()]
        fixes = {}
    return fixes, notes


def _search(e: Entry, db: Lookup) -> Record | None:
    first = e.surnames[0] if e.surnames else ""
    for search in (lambda: db.crossref_search(e.title, first, e.year), lambda: db.openalex_search(e.title, e.year)):
        hits = [r for r in search() if _plausible(e, r)]
        if hits:
            return max(hits, key=lambda r: _overlap(_tokens(e.title), _tokens(r.title)))
    return None


def verify(e: Entry, db: Lookup) -> Result:
    res = Result(e)
    db.failed.clear()
    record, doi_problem, searched = None, None, False
    if e.doi:
        record = db.crossref_doi(e.doi) or db.openalex_doi(e.doi) or db.s2_doi(e.doi)
        if record is None:
            doi_problem = f"No database has a record for the DOI {e.doi}."
        elif not _same_work(e, record):
            doi_problem = f"The DOI {e.doi} belongs to a different work: {describe(record, with_doi=False)}"
            record = None
        else:
            res.how = f"DOI found in {record.source}"
    if record is None and e.title and not _looks_like_book(e):
        searched = True
        record = _search(e, db)
        res.how = f"title search in {record.source}" if record else ""
    res.record = record
    if record:
        res.fixes, res.notes = compare(e, record)
        if doi_problem and "doi" in res.fixes:
            res.notes.insert(0, doi_problem)
        return res
    if doi_problem:
        res.notes.append(doi_problem)
    if searched:
        res.notes.append("A search by title and first author found no matching record.")
    elif e.title:
        res.notes.append("This looks like a book or another source these databases rarely index. Check it with a web search.")
    else:
        res.notes.append("Could not read a title from this reference.")
    if db.failed:
        res.notes.append(f"{', '.join(sorted(db.failed))} could not be reached. "
                         f"Run the check again before treating this reference as fabricated.")
    return res


# ---------- APA 7 output ----------

def _end(text: str) -> str:
    return text if text.endswith((".", "?", "!")) else text + "."


def _dash(pages: str) -> str:
    return re.sub(r"\s*[–—-]\s*", "–", pages)


def _initials(given: str) -> str:
    parts = [p for p in re.split(r"[\s.]+", given) if p]
    return " ".join("-".join(f"{x[0].upper()}." for x in p.split("-") if x) for p in parts)


def format_authors(authors: list[tuple[str, str]]) -> str:
    """APA 7 author list. Over 20 authors: the first 19, ". . .", then the last."""
    names = []
    for family, given in authors:
        family = family.title() if family.isupper() and len(family) > 1 else family
        names.append(f"{family}, {_initials(given)}" if given else family)
    if len(names) > 20:
        return ", ".join(names[:19]) + ", . . . " + names[-1]
    return ", & ".join(filter(None, [", ".join(names[:-1]), names[-1]])) if names else ""


def describe(r: Record, with_doi: bool = True) -> str:
    """The record as a one-line APA-style reference."""
    text = f"{format_authors(r.authors) or 'No authors listed'} ({r.year or 'n.d.'}). {_end(r.title)}"
    if r.journal:
        text += f" {r.journal}" + (f", {r.volume}" if r.volume else "") + (f"({r.issue})" if r.issue else "")
        text += (f", {_dash(r.pages)}." if r.pages else ".")
    return text + (f" https://doi.org/{r.doi}" if r.doi and with_doi else "")


def _split_raw(e: Entry) -> dict[str, str]:
    """The reference as written, with journal and volume in italics when they can be found."""
    if e.journal and e.volume:
        m = re.search(re.escape(e.journal) + rf",\s*{e.volume}\b", e.raw)
        if m:
            return {"pre": e.raw[:m.start()], "italic": m.group(0), "post": e.raw[m.end():]}
    return {"pre": e.raw}


def apa_parts(e: Entry, fixes: dict[str, str]) -> dict[str, str]:
    """pre / italic / post of an APA 7 journal reference. Fixed fields take the record's value,
    all other fields keep the list's wording (so sentence-case titles survive)."""
    v = {k: fixes.get(k, getattr(e, k)) for k in LABELS}
    if not (e.title and v["journal"] and v["volume"]):
        return _split_raw(e)  # not a journal article, keep it as written
    post = (f"({v['issue']})" if v["issue"] else "") + (f", {_dash(v['pages'])}" if v["pages"] else "") + "."
    post += f" https://doi.org/{v['doi']}" if v["doi"] else ""
    return {"pre": f"{v['authors']} ({v['year_label']}). {_end(e.title)} ",
            "italic": f"{v['journal']}, {v['volume']}", "post": post}


def fix_notes(res: Result) -> list[str]:
    e, r = res.entry, res.record
    out = []
    for k, new in res.fixes.items():
        if k == "authors":
            missing = [s for s in e.surnames if not _has_surname(s, r.names())]
            out.append(f"Authors: {', '.join(missing)} not in the {r.source} record." if missing else
                       f"Authors: {r.source} lists {len(r.authors)}, the list has {len(e.surnames)}.")
        else:
            new = _dash(new) if k == "pages" else new
            out.append(f"{LABELS[k]}: {getattr(e, k) or 'missing'} in the list, {new} in {r.source}.")
    return out


def docx_data(results: list[Result]) -> dict[str, list[dict[str, str]]]:
    """The input for build_docx.py. web_only stays empty for the agent's web search to fill."""
    data: dict[str, list[dict[str, str]]] = {"verified": [], "corrections": [], "web_only": [], "style_notes": [], "unresolved": []}
    for res in results:
        bucket = res.bucket
        ref = _split_raw(res.entry) if bucket == "unresolved" else apa_parts(res.entry, res.fixes)
        notes = (fix_notes(res) if bucket == "corrections" else []) + res.notes
        if notes:
            ref["note"] = " ".join(notes)
        data[bucket].append(ref)
    for refs in data.values():
        refs.sort(key=lambda ref: _fold(ref["pre"]))
    return data


TITLES = {"unresolved": "Not found", "corrections": "Details wrong", "style_notes": "For your judgment", "verified": "Verified"}


def render_report(results: list[Result], skipped: list[tuple[int, str]]) -> str:
    groups = {b: [r for r in results if r.bucket == b] for b in TITLES}
    out = ["# Reference check", "", f"Checked {len(results)} references against CrossRef, OpenAlex and Semantic Scholar.",
           "", "| Result | Count |", "|---|---|"] + [f"| {TITLES[b]} | {len(g)} |" for b, g in groups.items()]
    if skipped:
        out.append(f"| Skipped (no year found) | {len(skipped)} |")
    for bucket in ("unresolved", "corrections", "style_notes"):
        if groups[bucket]:
            out += ["", f"## {TITLES[bucket]}"]
        for res in groups[bucket]:
            out += ["", f"### Line {res.entry.line_no}", "", res.entry.raw, ""]
            out += [f"- {n}" for n in (fix_notes(res) if bucket == "corrections" else []) + res.notes]
            if bucket == "corrections":
                p = apa_parts(res.entry, res.fixes)
                out.append(f"- Corrected entry: {p['pre']}*{p.get('italic', '')}*{p.get('post', '')}")
            if res.record:
                out.append(f"- Record ({res.how}): {describe(res.record)}")
    if groups["verified"]:
        out += ["", "## Verified", ""] + [
            f"- Line {r.entry.line_no}: {', '.join(r.entry.surnames[:2]) or r.entry.raw[:40]} ({r.entry.year_label}), {r.how}"
            for r in groups["verified"]]
    if skipped:
        out += ["", "## Skipped lines (no year in parentheses)", ""] + [f"- Line {no}: {text}" for no, text in skipped]
    return "\n".join(out) + "\n"


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="Check an APA 7 reference list against CrossRef, OpenAlex and Semantic Scholar.")
    ap.add_argument("input", type=Path, help=".txt or .md with one reference per line, or a .docx manuscript")
    ap.add_argument("--out", type=Path, default=Path("verify-references-output"), help="folder for report.md and docx_data.json")
    ap.add_argument("--email", default=os.environ.get("VERIFY_REFERENCES_EMAIL"),
                    help="optional contact email, sent to CrossRef only")
    args = ap.parse_args(argv)

    entries, skipped = [], []
    for no, text in extract_references(read_paragraphs(args.input)):
        entry = parse_entry(text, no)
        if entry:
            entries.append(entry)
        else:
            skipped.append((no, text))
    if not entries:
        print(f"No references with a (year) found in {args.input}.", file=sys.stderr)
        return 1

    db = Lookup(args.email)
    results = []
    for i, entry in enumerate(entries, 1):
        print(f"[{i}/{len(entries)}] {entry.raw[:80]}", file=sys.stderr)
        results.append(verify(entry, db))
        time.sleep(0.2)

    args.out.mkdir(parents=True, exist_ok=True)
    (args.out / "report.md").write_text(render_report(results, skipped), encoding="utf-8")
    data = docx_data(results)
    (args.out / "docx_data.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote {args.out / 'report.md'} and {args.out / 'docx_data.json'}")
    print(", ".join(f"{len(refs)} {name}" for name, refs in data.items() if name != "web_only")
          + (f", {len(skipped)} skipped" if skipped else ""))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
