---
name: verify-references
description: Checks an APA 7 reference list against CrossRef, OpenAlex and Semantic Scholar, then builds a corrected .docx with verified references in green and items for manual review in orange. Catches fabricated or hallucinated citations, DOIs that point to a different paper, and wrong authors, years, journals, volumes and page ranges. Needs no API keys. Use when the user shares a reference list or manuscript (.txt, .md, .docx or pasted text) and wants it checked, asks whether citations are real, asks to verify, fact-check or clean up a bibliography, or wants a corrected APA 7 reference list. Also triggers on /verify-references.
license: MIT
---

# Verify references

Check every reference in a list against scholarly databases, fill the gaps with a web search, and hand back a clean APA 7 .docx. Paths below are relative to the folder that holds this file.

## What you produce

In an output folder (the user's choice, or `verify-references-output/` in the working directory):

1. `report.md`: the audit trail. Every reference is listed as not found, details wrong, for your judgment, or verified, with what the database record says.
2. `docx_data.json`: the entries for the document, already formatted in APA 7.
3. `references_checked.docx`: the deliverable. Verified references in green, then an orange section with corrections applied, sources confirmed on the web, judgment calls, and anything that could not be verified.

## Stage 1: database check

```bash
python scripts/verify_refs.py <references> --out <folder>
```

- `<references>` is a `.txt` or `.md` file with one reference per line, or a `.docx` manuscript. The script reads the lines after the last References (or Bibliography) heading and stops at the next heading.
- For pasted text, a PDF or any other format, first write the reference list to a `.txt` file, one reference per line, exactly as written. Do not fix anything while copying.
- Needs Python 3.10+ and the standard library only. No API keys. Only reference details (title, first author, year, DOI) are sent to CrossRef, OpenAlex and Semantic Scholar.
- Optional: `--email <address>` joins CrossRef's polite pool. Only pass an address the user gave you for this purpose. `OPENALEX_API_KEY` and `S2_API_KEY` environment variables raise rate limits for long lists.

How the script sorts references:

- **Verified:** the DOI or a title search finds the work, and authors, year, journal, volume, issue, pages and DOI agree.
- **Details wrong** (`corrections`): the same work, with fields that differ from CrossRef. The corrected entry takes CrossRef's values for those fields and keeps the list's wording for everything else.
- **For your judgment** (`style_notes`): a one-year difference (online first vs print), slightly different title wording, or a difference reported by OpenAlex or Semantic Scholar, which are less complete than CrossRef.
- **Not found** (`unresolved`): no record, or the DOI belongs to a different work and no search matches. If a note says a database could not be reached, run the check again before calling anything fabricated.

## Stage 2: web search for what is left

For each unresolved entry, and any judgment call worth a second look, use your own web search tool. No API key is needed. Look for the publisher page, the journal's table of contents, PubMed, a library catalogue or Google Scholar. For books and chapters, confirm publisher, edition and ISBN. For reports and proceedings, confirm the organisation or conference and the year.

Then edit `docx_data.json`:

- Confirmed on the web: move the entry from `unresolved` to `web_only`, format it in APA 7, and set `note` to what you checked and the source URL.
- Found with different details: fix the entry, move it to `corrections`, and say in `note` what changed and where the evidence is.
- Still nothing: leave it in `unresolved` and add to `note` what you searched.

**Never fabricate metadata.** If no source confirms an author list, year, volume or page range, keep the user's original value and say so in the note. This skill is only useful if nothing in the output is made up.

Each entry is `{"pre": ..., "italic": ..., "post": ..., "note": ...}`. `italic` holds the journal name and volume (or a book title), `pre` is everything before it and `post` everything after it.

## Stage 3: build the .docx

```bash
python scripts/build_docx.py <folder>/docx_data.json <folder>/references_checked.docx
```

Needs `python-docx`. If it is missing, tell the user and offer to run `pip install python-docx`.

## Reporting back

Lead with the number of real problems: references not found, then references with wrong details. Keep it short and scannable, and use a small table when it fits. If the user already reviewed the list, say which of their findings the check confirms and point out anything new. The new findings matter most.

A reference that is not found is not proof of fabrication. Say "could not be verified" unless the evidence is clear, such as a DOI that belongs to another paper and no matching title anywhere.

## APA 7 reminders

- Authors: `Surname, I. I., Surname, I., & Surname, I.`, with a comma and `&` before the last author, for up to 20 authors. With 21 or more, list the first 19, then `. . .`, then the last author.
- Article titles in sentence case. Journal names in title case and italics, with the volume also in italics: *Journal Name, 12*(3), 45–67.
- Book titles in sentence case and italics.
- Page ranges use an en dash (–). An article number takes the place of pages (e2422633122, or Article 102345).
- DOIs as `https://doi.org/10.xxxx/xxxxx`, with no "doi:" prefix and no full stop after.

## Common errors this finds

- A wrong co-author, often an author list that changed between preprint and final version.
- Wrong pages, volume or issue, often copied from an online-first record or a neighbouring article.
- A truncated or mistyped DOI. The title search then finds the right one.
- A DOI that belongs to another paper, a common sign of a fabricated reference.
- The right paper cited in the wrong journal.

An online-first year that differs by one from the print year is not an error. APA 7 accepts the year of the version the author read, so the script reports it as a judgment call.
