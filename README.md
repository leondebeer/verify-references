# verify-references

An Agent Skill that checks a reference list against CrossRef, OpenAlex and Semantic Scholar and gives you a corrected APA 7 reference list as a Word document. It needs no API keys.

It catches fabricated references, DOIs that point to a different paper, and wrong authors, years, journals, volumes, issues and page ranges. Verified references come out in green. Corrections, judgment calls and anything it could not verify go into an orange review section, each with a note that says what was found.

## How it works

1. **Database check.** `scripts/verify_refs.py` looks up each reference by DOI, or by title and first author when the DOI is missing or wrong. No AI is involved in this step, so it cannot invent anything.
2. **Web search.** The agent uses its own search tool for whatever the databases could not confirm, such as books, chapters and reports.
3. **Word document.** `scripts/build_docx.py` builds the green and orange .docx.

## Install

For Claude Code, clone the repository into your skills folder. This command works in macOS and Linux terminals and in Windows PowerShell:

```bash
git clone https://github.com/leondebeer/verify-references "$HOME/.claude/skills/verify-references"
```

Then ask Claude to check a reference list, or type `/verify-references path/to/references.txt`.

For Codex, clone it into `~/.agents/skills` instead:

```bash
git clone https://github.com/leondebeer/verify-references "$HOME/.agents/skills/verify-references"
```

Codex runs commands in a sandbox with no internet access by default, which blocks the database check. Start Codex with network access for the session:

```bash
codex -c sandbox_workspace_write.network_access=true
```

Then type `$verify-references path/to/references.txt`, or pick the skill from `/skills`. Without network access, every reference ends up under "Not found" with a note that the databases could not be reached. The setting opens the network to every command Codex runs in that session, so use it only when you check references. Codex's [security documentation](https://learn.chatgpt.com/docs/agent-approvals-security) shows how to allow only `api.crossref.org`, `api.openalex.org` and `api.semanticscholar.org`.

The folder follows the open [Agent Skills](https://agentskills.io) format (a `SKILL.md` plus scripts), so other tools that load Agent Skills can use the same folder. Check your tool's documentation for where it looks for skills, and allow network access if the tool runs commands in a sandbox.

## Requirements

- Python 3.10 or newer. The database check uses only the standard library.
- `pip install python-docx` for the Word document step (or `pip install -r requirements.txt`).
- Internet access.

## Run the scripts yourself

```bash
python scripts/verify_refs.py examples/sample-references.txt --out results
python scripts/build_docx.py results/docx_data.json results/references_checked.docx
```

The input can be a `.txt` or `.md` file with one reference per line, or a `.docx` manuscript. For a manuscript, the script reads the paragraphs after the References heading.

**`examples/sample-references.txt` contains deliberate errors:** one fabricated reference, one wrong co-author and one set of wrong page numbers. The check should report 6 verified, 2 with wrong details and 1 not found.

Options:

- `--email you@example.org` (or the `VERIFY_REFERENCES_EMAIL` environment variable) adds a contact address for CrossRef's polite pool. Without it, no email address is sent anywhere.
- `OPENALEX_API_KEY` and `S2_API_KEY` environment variables (both keys are free) raise the rate limits if you check long lists often.

Tests run offline with the standard library:

```bash
python -m unittest discover -s tests
```

## Privacy

The scripts send only reference details (title, first author surname, year and DOI) to CrossRef, OpenAlex and Semantic Scholar. The rest of a manuscript stays on your machine. In the web search step, queries go through the search tool your agent uses.

## Limits

- APA-style references only. Each reference must sit on one line (or in one Word paragraph) with a year in parentheses. Lines without a year are listed as skipped in the report.
- The databases cover journal articles well and books and reports poorly, so expect those to need the web search step.
- "Not found" is not proof that a reference is fabricated. Read the note, and run the check again if a database could not be reached.
- Volume, issue and page corrections come from CrossRef. If its record is wrong, the correction is too, which is why every change is listed for review.
- Title capitalization is not checked. Keep article titles in sentence case yourself.
- OpenAlex and Semantic Scholar limit use without a key. On long lists some lookups may fail, and the report says when that happens.

## License

MIT. See [LICENSE](LICENSE).
