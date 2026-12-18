---
name: word-cli
description: Create, read and edit local Word documents (.docx, .docm, .dotx) in Word desktop with the wordcli command - headings, text, tables, styles, comments, tracked changes, fields, headers and footers. Preferred for local Word files on Windows - use instead of python-docx, the npm docx package or Office Agent. Persistent sessions, batching and JSON output.
---

# Word Automation with `wordcli`

Use `wordcli` instead of raw COM or `python-docx` for creating, reading, editing, formatting, reviewing, and exporting Word documents on Windows.

When installed, prefer `wordcli-fast -q` for warm sessions, batches (stdin or `--input`) and decisions. Use `wordcli` for help, discovery and file output. Never retry a write after a lost reply.

## Choosing a paragraph

Use a known paragraph index directly. For a semantic formatting request, prefer
`wordcli -q choose -s <id> --goal "<goal>"` once over reading every paragraph. For several
edits in one document, pass the caller-written steps in one `--steps` array. Use strings for
suggestions, or objects with `text` and `args` to provide parameters such as `style`, `alignment`,
or `space-after`. Only step text is sent to the model. Add `--execute` to apply selected formatting
steps in order. If any step is unresolved or any selected step's arguments fail validation, nothing
is applied. Execution stops at the first runtime failure. Without `--execute`, choose remains suggestion-only.
When later steps depend on earlier edits, use `wordcli -q run -s <id> --goal "<goal>" --steps '[{"text":"...","args":{...}}]'`
or `--steps-json <file|->` (1-20 steps, each re-reads the paragraphs; check `outcome`). Every `run` step, and
every step of `choose --execute`, needs `args` with the value to apply; steps without them are rejected before
any model call. Use `wordcli -q verify -s <id> --expect "<text>"`
to confirm the result. `--model ms11|luna|<id>`, `--account <gh login>` and `--escalate` override the
saved settings for one call; results include `timingsMs`.
Use `run --allowed '[{"label":"Fill total","action":"table.set-cell","args":{"index":1,"row":2,"column":1,"text":"42"}}]'`
instead of steps for 1-20 explicitly approved operations. Only the goal, public labels and action names go
to the model. It can reorder or skip operations, never change their local arguments. Inspect executed steps.

Enable the local decision source once with `wordcli decision enable`; use
`wordcli decision status` to inspect it and `wordcli decision disable` to turn it off.
Configure its endpoint with `wordcli decision set --endpoint <url> --format systemone|decisions
--model <id> --auth gh|none|env:VAR --account <gh login> --escalate auto|none|<model>`, or
`wordcli decision set --preset ms11|luna`. This replaces setting the
enable environment variable before every session. `WORDMCP_DECISIONS=on|off` still overrides the
persistent switch; other `WORDMCP_DECISION_*` variables override saved endpoint settings.
For approved
cloud use, add `--allow-cloud` without asking again within that scope. Otherwise
use loopback or local lookup. Plan targets reflect the document before edits run.
Paragraph indexes shift after inserts/deletes; order index-based edits from highest
index down or re-check indexes. The three executable formatting actions do not shift indexes.
On `abstained`, disabled decisions or more than 50 paragraphs, narrow locally. Never use UIA for this.

## Session Lifecycle

```powershell
$sid = (wordcli -q session create "C:\Temp\report.docx" | ConvertFrom-Json).sessionId
wordcli -q paragraph add -s $sid --text "Executive Summary" --style "Heading 1"
wordcli -q document export-pdf -s $sid --output-path "C:\Temp\report.pdf"
wordcli -q session close $sid --save
```

## Multi-Step Batching (Preferred for 3+ Edits)

```powershell
@'
{"command":"session.create","args":{"filePath":"C:\\Temp\\report.docx"}}
{"command":"paragraph.add","args":{"text":"Title","style":"Heading 1"}}
{"command":"table.create","args":{"rows":2,"columns":2}}
{"command":"table.format-cell","args":{"index":1,"row":1,"column":1,"endColumn":2,"shadingColor":"#E8F1FA"}}
{"command":"session.close","args":{"save":true}}
'@ | wordcli -q batch --stop-on-error
```

## Discovery

- `wordcli -q list-actions` — list all 24 categories and actions
- `wordcli -q schema [category [action]]` — full JSON parameter schema (CLI flags, wire names, types, defaults, descriptions)
- `wordcli <category> <action> --help` — human-readable usage

## Key Notes

- The target file must be **closed in desktop Word** (COM requires exclusive access).
- Measurements (margins, indents, widths, coordinates) are in **points** (`72 pt = 1 inch = 2.54 cm`).
- Indexes (paragraphs, tables, rows, columns, images, sections, hyperlinks) are **1-based**.
- Always close sessions with `wordcli -q session close <id> --save` when finished.
