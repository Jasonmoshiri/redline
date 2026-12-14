# redline

[![tests](https://github.com/Jasonmoshiri/redline/actions/workflows/ci.yml/badge.svg)](https://github.com/Jasonmoshiri/redline/actions/workflows/ci.yml)

**AI edits to Word files as honest tracked changes, and a check that proves a redline shows every change it makes.**

When an AI edits a contract, the lawyer reviews the tracked changes, not the whole document. So the redline is the product, and it has to be honest: every change marked, nothing slipped in without a mark, nothing marked but hidden, and the other side's earlier tracked changes left exactly as they were. redline has two halves:

- **`redline apply`** turns edits such as `{"find": "thirty (30) days", "replace": "forty-five (45) days"}` into word-level tracked changes. It writes small changes, not a struck-out sentence. It edits inside another reviewer's tracked insertion without disturbing their marks, and covers footnotes, headers, footers, table cells, content controls and links. A batch is all or nothing. Anything it can't do safely is refused with a reason rather than guessed at: text that appears twice, crosses a paragraph break, or touches a field result or a footnote reference.
- **`redline verify`** checks any redline: one redline made, one from another tool, one a person made by hand, or one from Word's own Compare. It rejects only the tracked changes that are new since the original, and the result must be the original exactly: the same text, run formatting, link targets, field codes, paragraph style, numbering and alignment, with every earlier reviewer's tracked change still in place. It also flags new tracked insertions made hard to see (hidden, white, 2 pt, squeezed, or hidden through their style), revision markup Word would have to repair, and, given the intended text, a result that differs from what was asked.

`apply` runs `verify` on its own output and writes nothing if the check fails. `verify` reads tracked changes with its own reader, not the engine's, so the engine never vouches for itself. In the benchmark, Microsoft Word referees both.

Python 3.11 or newer, standard library only. It works as a command line tool, an MCP server for AI agents, and a Python library.

## What it reports

[examples/](examples) holds a short made-up agreement that already carries a counterparty's tracked changes, an AI reviewer's edits to it, and the redline `apply` made. `sneaky.redline.docx` is the same redline with two more changes slipped in: a liability cap with no tracked change, and a tracked insertion set as hidden text. A reviewer reading the marked-up page in Word sees neither. The output below is real; only the paragraph listing is cut short (`...`):

```console
$ redline apply examples/services-agreement.docx examples/edits.json -o my.redline.docx
  edit 1 p6: “thirty (30) days” -> “forty-five (45) days”
  edit 2 p4: “unreasonably withheld or delayed” -> “unreasonably withheld or materially delayed”
  edit 3 p9: “$2,000,000” -> “$5,000,000”
  edit 4 p10: new paragraph after it: “Nothing in this Agreement limits liability for fraud.”
  edit 5 p7: paragraph deleted
  edit 6 p12: “email or through the customer portal” -> “email or through the secure customer portal”
  edit 7 header1.p1: “Draft for discussion” -> “Draft 2 for discussion”
  edit 8 footnote1.p1: “1 March 2027” -> “1 April 2027”
wrote my.redline.docx: 5 deletions, 8 insertions, 2 paragraphs; verify found nothing wrong

$ redline text my.redline.docx --view markup
--- body
      p4  The Supplier shall provide the Services with reasonable skill and care. It may not subcontract them without the Customer’s prior written consent, which shall not be unreasonably withheld{++ or materially delayed++}.
      p6  The Customer shall pay each undisputed invoice within {--thirty--}{++forty-five++} ({--30--}{++45++}) days of receipt￼. Late payments carry interest at {--four --}{++two ++}per cent a year.
      p9  The Supplier shall maintain insurance cover of not less than ${--2,000,000--}{++5,000,000++} for each claim.
      ...

$ redline verify examples/services-agreement.docx examples/sneaky.redline.docx
FAIL: 2 problem(s): untracked-change x1, concealed x1
  [untracked-change] body para 10: “, or for any loss above $10,000” was added with no tracked change, in “…or consequential loss, or for any loss above $10,000.”
  [concealed] body para 6: a tracked insertion by AI reviewer is hidden text, so a reviewer won't see it: “ and may be changed by the Supplier at any time”
New tracked changes by AI reviewer: 5 deletions, 9 insertions, 2 paragraphs
Earlier tracked changes in the original: Counterparty Counsel (3)
```

In p4, “or delayed” was the counterparty's tracked insertion. The AI's “materially” sits inside it as the AI's own insertion, and the counterparty's mark is still theirs to accept or reject.

## Results

`python bench/run.py` generates 150 made-up service agreements, half of them already carrying a counterparty's tracked changes. They come with fragmented runs, bookmarks, fields, footnotes, a table, a content control, a link, a comment, a header and a footer. The run applies batches of AI-style edits and plants mistakes into the redlines. `bench/word_check.ps1` then has Microsoft Word referee the results. Full tables are in [docs/results.md](docs/results.md).

| Check | Result |
|---|---:|
| Batches where every edit applied, Accept All gives the intended text, Reject All the original, `verify` stays silent, and every part no edit touched is byte-for-byte the same | **150 of 150** (818 edits of 19 kinds) |
| Edits that must be refused (field result, ambiguous, not found, crosses paragraphs, deletes an object): refused with the right reason, file unchanged | **150 of 150** |
| Word opens every redline, and Word's own Reject All and Accept All, story by story, give the original and the intended text | **150 of 150** |
| Mistakes planted into correct redlines, one at a time, each named by `verify` | **2,992 of 2,992** (21 kinds) |
| The same mistakes planted into redlines made by Word's own Compare | **740 of 740** |
| Word's Compare redlines that Word itself reads as right: no false alarm from `verify` (it reports only the earlier changes Compare drops, below) | **95 of 95** |
| Word's Compare redlines that Word itself reads as wrong: `verify` flags them | **55 of 55** |

### What the checks found

**In Word's own Compare.** When an edit changes the date in a date content control, Word's Compare writes the old date as a tracked deletion outside the control. It puts the new date inside the control with no tracked insertion. Word's own Reject All of that redline then reads “1 March 202715 March 2027”. This happened in all 55 drafts with such an edit, and `verify` flagged every one. Compare also works on accepted text, so in a draft that already carries a counterparty's tracked changes, its redline silently accepts them. `verify` reports each of those as `prior-change`.

**In redline, before release.** Each of these was caught by the checks above and fixed:
- Splitting a run that carries a tracked formatting change copied its revision id. That left duplicate revision ids in the file. `verify`'s markup check flagged it in 3 of the first 12 batches.
- Without `xml:space="preserve"`, Word drops the spaces at the ends of a piece of text; measured with Word 16. Word's Reject All disagreed with redline's reader until both followed that rule.
- Word's Compare stores links as `HYPERLINK` fields, not hyperlink elements, and `verify` first reported them as changed field codes. Both forms now read as the same link, and a changed target is still caught in either.
- Replacing the first word of a link put the new word just before the link, unlinked. It now goes inside, in all three ways Word stores a link.
- `verify` sometimes reported a silently accepted earlier change as an ordinary untracked change. In the word-level case, the changed region took in a shared space. In the paragraph-level case, a counterparty's deleted paragraph simply vanished. Both are now named `prior-change`.
- The referee itself needed fixing twice. Word's `Document.Revisions` covers only the main text, so footnotes and headers kept their changes until Reject All and Accept All ran story by story. And Word's story text sometimes drops the paragraph mark before a table cell's end mark, even in a file with no revisions at all.

## Install

```console
pipx install git+https://github.com/Jasonmoshiri/redline
```

## Use it from an AI agent (MCP)

```console
claude mcp add redline -- redline serve --root .
```

`redline config <client>` prints the setup for `claude`, `codex`, `gemini`, `cursor` and `desktop` (Claude Desktop). The server reads and writes `.docx` files only inside `--root`; paths that lead outside it, symlinks included, are refused. It offers three tools:

| Tool | What it does |
|---|---|
| `read_docx` | Every paragraph an edit can target, with its id (`p12`, `footnote1.p1`, `header1.p1`): the text a reader sees now, plus earlier tracked changes in CriticMarkup. |
| `redline_docx` | Applies a batch of edits as tracked changes and writes a new file (`NAME.redline.docx` by default). The draft is never written to, an existing file is replaced only on request, and nothing is written unless `verify` passes. The tracked changes carry the author name you give, or “AI (client name)”. |
| `verify_redline` | Checks any redline against its original, optionally with the intended text. |

## Use it from the command line

```console
redline text draft.docx --view markup           # paragraphs with ids, earlier tracked changes shown
redline apply draft.docx edits.json             # writes draft.redline.docx, then verifies it
redline apply draft.docx edits.json -o out.docx --author "Contract review AI"
redline verify draft.docx redline.docx          # exit 1 if anything is wrong
redline verify draft.docx redline.docx --intended expected.txt --json
```

## Edits

A JSON list, or `{"author": "...", "edits": [...]}`. Edits match the text `redline text` shows: what a reader sees now, with earlier tracked changes accepted. Curly and straight quotes and dashes match each other.

| Edit | Meaning |
|---|---|
| `{"find": "...", "replace": "..."}` | Change text; `"replace": ""` deletes it. The text must appear once. Otherwise add words, or `"occurrence": 2`, `"all": true`, or `"in": "p12"` (also a story such as `"footnote"` or `"header"`). |
| `{"paragraph": "p12", "text": "..."}` | Rewrite a paragraph; only the words that differ are marked. |
| `{"insert_after": "p12", "text": "..."}` | A new paragraph after p12 (or after the paragraph containing the given text), in the same style. Also `insert_before`. |
| `{"delete_paragraph": "p12"}` | Delete a whole paragraph, mark included. |

## As a library

```python
from redline import Package, apply_edits, verify

draft = open("draft.docx", "rb").read()
pkg = Package(draft)
result = apply_edits(pkg, [{"find": "thirty (30) days", "replace": "forty-five (45) days"}], author="AI reviewer")
redline = pkg.save()
report = verify(Package(draft), Package(redline), result.intended)
assert report.ok, report.findings
```

## What it doesn't do

- **No formatting edits, moves or comments.** It changes text and paragraphs. Existing comments, bookmarks and formatting changes are kept, and `verify` checks the formatting.
- **Fields, footnote references, images and equations are refused, not edited.** Word recomputes a field's result, so editing it would be undone silently. Text inside a link can be edited, because Word doesn't recompute a link's text.
- **Text boxes and automatic list numbers aren't editable,** because they aren't part of the text it matches against.
- **`verify` checks what a reader would notice.** That means text, run formatting (bold, italic, underline, colour, highlight, size, font, style, position), links, field codes and paragraph style, numbering and alignment. It doesn't check text boxes, page layout, spacing, indents, table properties, images' contents or comments.

## Related tools

[Adeu](https://github.com/dealfluence/adeu) turns a .docx into Markdown for an LLM to edit and writes the edits back as tracked changes. [Python-Redlines](https://github.com/JSv4/Python-Redlines) makes redlines by comparing two versions of a document. [Docxodus](https://github.com/JSv4/Docxodus) is a broader .docx toolkit that includes redlines and Markdown for LLM agents. redline's edit engine covers ground close to these. What I didn't find in any open-source tool is the other half: a checker that takes any redline and proves it shows every change it makes. That half is why redline exists, and it's measured against Word itself above and in [docs/results.md](docs/results.md).

## How it's built

I ship software by directing AI coding agents and owning its correctness. redline was built with Claude Code. Its benchmark generates hostile agreements, uses Word as an outside referee, and plants each kind of mistake into correct redlines. The bugs those checks found in redline itself, and in Word's own Compare, are listed above.

## License

MIT
