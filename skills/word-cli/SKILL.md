---
name: word-cli
description: Automate Microsoft Word documents (.docx, .docm, .dotx) using the wordcli command-line tool with persistent sessions, batching, and JSON output.
---

# Word Automation with `wordcli`

Use `wordcli` instead of raw COM or `python-docx` for creating, reading, editing, formatting, reviewing, and exporting Word documents on Windows.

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
