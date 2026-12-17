# WordMcp CLI

A command-line companion to the Word MCP Server. It uses the same command interfaces and
background session service, so scripts and agents can automate Word without driving MCP
directly.

> **Windows only.** Microsoft Word 2016 or later (desktop) must be installed.

## Install

```powershell
dotnet tool install --global WordMcp.CLI
```

This installs the `wordcli` command.

## Workflow

```powershell
wordcli session open "C:\Docs\report.docx"
# {"success":true,"sessionId":"...","filePath":"C:\\Docs\\report.docx"}

wordcli document get-info --session <SESSION_ID>
wordcli text find -s <SESSION_ID> --search-text "quarter"
wordcli paragraph add -s <SESSION_ID> --text "A final note"
wordcli table read -s <SESSION_ID> --index 1

wordcli session close <SESSION_ID> --save
```

For multi-step automation in a single launch, pass JSON or NDJSON to `wordcli batch` (session IDs
returned by `session.open`/`session.create` are captured automatically):

```powershell
@'
{"command":"session.create","args":{"filePath":"C:\\Docs\\demo.docx"}}
{"command":"paragraph.add","args":{"text":"Title","style":"Heading 1"}}
{"command":"session.close","args":{"save":true}}
'@ | wordcli batch --stop-on-error
```

The batch sends commands sequentially over one connection, without a ping per command.
Ordinary command errors only stop the batch with `--stop-on-error`. A lost or malformed
reply always stops it: the last change may already have been applied. Check the document
before retrying. A batch does not roll back earlier changes.

The first document command starts a per-user background service without holding caller stdout/stderr
pipes open. Sessions remain available across separate `wordcli` processes, and the service exits
after its idle timeout when no sessions are open.

```powershell
wordcli service start
wordcli service status
wordcli service stop
wordcli list-actions
```

Every `[ServiceCategory]` command exposes the actions declared by the Word command interfaces:

```text
wordcli <category> <action> --session <ID> [OPTIONS]
```

Run `wordcli --help`, `wordcli <category> --help`, or
`wordcli <category> <action> --help` for the generated command and option list.

## Decision suggestions

`wordcli choose` asks the configured decision model to suggest a paragraph target and action.
With `--steps`, it resolves every caller-written step in one model call. Steps may be strings or
objects with `text` and optional action `args`; only `text` is sent to the model. By default it only
returns a decision. Add `--execute` to apply selected style, alignment, or paragraph-format steps
in plan order. Execution is refused without applying changes if any step is unresolved or pre-validation
fails, and stops at the first runtime failure. The supported scope is the full
current document when it contains at most 50 paragraphs. Larger documents are rejected rather than
silently assessing only a prefix. Each target label, including paragraph metadata and text excerpt,
is capped at 256 characters. `--threshold` accepts values from 0.5 to 1 (default 0.75). Plan steps
must be a JSON array of 1-10 strings or objects, with step text of 1-200 characters.

```powershell
wordcli choose --session <SESSION_ID> --goal "Which paragraph should be the document title?" --threshold 0.8
wordcli choose --session <SESSION_ID> --goal "Format the requested content" --steps '["Make paragraph 2 a heading","Align paragraph 4 center"]'
wordcli choose --session <SESSION_ID> --goal "Format the title and summary" --steps '[{"text":"Make the title a heading","args":{"style":"Heading 1"}},{"text":"Center the summary","args":{"alignment":"center"}}]' --execute
```

Plan targets reflect the document state before the plan runs. Executable actions are limited to
`paragraph.set-style`, `paragraph.set-alignment`, and `paragraph.format`, which do not shift paragraph
indexes. Each object accepts action parameters such as `{"style":"Heading 1"}`,
`{"alignment":"center"}`, or `{"space-after":12}`. Unknown argument names and malformed values are
rejected before the decision request; arguments are never included in the model input. The output
includes the plan, per-step execution status/result/error, model names, escalation counts, token
usage, and `timingsMs` (`collect`, `decide`, `execute` when executed, `total`). Without `--execute`,
existing suggest-only behavior is unchanged.

`wordcli run` executes 1-20 steps one at a time: each step re-reads the paragraphs, lets the model pick
the paragraph and action, and applies it with that step's `args`, so later steps see earlier changes.
It stops at the first non-completed step; `outcome` is `completed`, `abstained`, `stuck`, `stale`, or
`failed`. `wordcli verify` asks whether an expectation holds for the current paragraphs and returns
`verified`, `not-verified`, or `uncertain`. Both exit 0 for every outcome and non-zero only on errors.

```powershell
wordcli run --session <SESSION_ID> --goal "Format the report" --steps '[{"text":"Make the title a heading","args":{"style":"Heading 1"}}]'
wordcli run --session <SESSION_ID> --goal "Format the report" --steps-json steps.json   # or --steps-json - < steps.json
wordcli verify --session <SESSION_ID> --expect "The first paragraph uses the Title style"
```

Every `run` step (and every `choose --execute` step) needs `args` with the value to apply; steps
without args are rejected before any decision call.

For a bounded run, supply `--allowed` **instead of** steps. The model chooses the order of
1-20 approved operations. Each can run at most once, and the model can finish early. Only the
goal, unique public labels and action names are shared; never put private values in those fields.
`args` fixes the complete target and values locally. Completed operations aren't rolled back.

```powershell
wordcli run -s <SESSION_ID> --goal "Read the introduction, then fill in the total" --allowed '[{"label":"Fill total","action":"table.set-cell","args":{"index":1,"row":2,"column":1,"text":"42"}},{"label":"Read introduction","action":"bookmark.get-text","args":{"name":"Intro"}}]'
```

Allowed operations and exact arguments: `table.read(index)`, `table.set-cell(index,row,column,text)`,
`table.set-style(index,style)`, `content-control.set-text(id,text)` (no multiple-match tags),
`bookmark.get-text(name)` and `shape.read(name)` (one exact name). Table coordinates are 1-based.
Inspect `steps` to see what actually ran. Use direct reads to confirm changes to non-paragraph objects.

`choose`, `run`, and `verify` accept `--model <ms11|luna|ID>`, `--account <gh login>`, and
`--escalate <auto|luna|ms11|none|MODEL>` to override the saved settings for one call. A preset model
switches the endpoint too; `luna` is a cloud endpoint and needs `--allow-cloud`.

Decisions are disabled by default. The `decision` CLI command manages persistent settings in
`%APPDATA%\wordmcp\decision.json` (`WORDMCP_DECISION_CONFIG` overrides the path):

```powershell
wordcli decision status
wordcli decision set --endpoint "http://127.0.0.1:PORT/" --format systemone --model "your-model" --auth none --escalate none
wordcli decision set --preset luna --account your-gh-login   # ms11 or luna: endpoint, format, model and gh auth
wordcli decision enable
# Later: wordcli decision disable
# Remove saved settings: wordcli decision reset
```

The command prints the JSON from the local decision-settings API. `WORDMCP_DECISIONS=on|off`
overrides the persisted enable/disable switch. The remaining environment variables also override
their saved setting and remain supported:

```powershell
$env:WORDMCP_DECISION_ENDPOINT = "http://127.0.0.1:PORT/"
$env:WORDMCP_DECISION_MODEL = "your-model"
$env:WORDMCP_DECISION_FORMAT = "systemone" # or "decisions"
$env:WORDMCP_DECISION_AUTH = "none"       # or "gh", or "env:VARIABLE_NAME"
```

The persistent switch replaces setting `WORDMCP_DECISIONS=on` before each session; use the
environment switch when an explicit per-process override is needed. Endpoint environment variables
must still be set before starting the CLI service or MCP process. If the CLI service is already
running, close your sessions before restarting it to apply environment changes. Cloud processing
remains denied unless the invocation also includes `--allow-cloud`. The default endpoint is GitHub
Copilot System One; only grant consent for approved goals and paragraph excerpts.
The MCP tool is `word_choose` and accepts the equivalent `allow_cloud` and `threshold`
arguments plus an optional `steps` array of strings or `{ "text": "...", "args": {...} }` objects,
and `execute: true` to run selected steps. `word_run` (`goal`, either `steps` or `allowed`) and `word_verify`
(`expectation`) mirror the CLI commands; all three accept `model`, `account`, and `escalate`.

Commands print one JSON object to stdout. Errors have `success: false` and use a non-zero exit
code. `--output` / `-o` writes JSON to a file; for screenshot output it decodes the returned
Base64 image instead.

## Optional native launcher (local build)

`wordcli-fast.exe` is an optional Windows x64 companion, not a replacement for `wordcli.exe`.
Use the local installer from the repository root to package/install the managed tools and publish
`wordcli-fast.exe` beside them:

```powershell
.\scripts\install-local.ps1 -Version 0.1.0-local.1
```

The optional native publish targets .NET 10 and requires its SDK and the Windows C++ build tools;
the managed tools use the repository-pinned .NET 9 SDK.

Keep both executables together. With a running CLI service, `wordcli-fast` sends `session`
(`file`) `open`, `create`, `close` and `list` directly over the pipe. These use the same
options and absolute document paths as `wordcli`. Ordinary tool calls such as
`wordcli-fast document get-info -s <ID>` are parsed by the managed service after a compatibility check.
`choose`, `run`, `verify`, and `decision status` are also forwarded natively with identical JSON
output when the service sees the same decision environment variables and settings path; otherwise,
and for `--steps-json`, they use the managed executable.

`wordcli-fast batch` accepts the same NDJSON or JSON array on stdin or via `--input` / `-i`.
The launcher checks batch support and the decision environment **before reading input**.
A cold service, older service or mismatched settings cause a handoff to `wordcli` with stdin
intact. Otherwise, the launcher reads input paths relative to the caller. The managed daemon
checks the entire batch (including decision overrides and `allowCloud` consent) and maps
argument names before any step runs. Preflight and sequential command replies share one
connection. `-s`, automatic session capture, `--stop-on-error`, per-step JSON and exit codes
work as in `wordcli batch`. A lost reply stops execution; no command is automatically replayed.

```powershell
wordcli-fast batch --input .\commands.ndjson --stop-on-error
Get-Content .\commands.ndjson -Raw | wordcli-fast batch -s <ID>
```

Help, discovery, file output (`-o` / `--output`), other decision and session commands, and cold starts use the
adjacent managed executable.
Set `WORDMCP_CLI_TRACE=1` for route diagnostics on stderr; use `wordcli` to bypass the launcher.

### Headless batch measurement

Windows x64 Release builds, managed .NET 9 vs .NET 10 NativeAOT, with a private fake pipe
server using the real managed preflight. The five stdin steps were `file.create`,
`paragraph.add`, `text.replace`, `document.get-info` and `session.close`. The test verifies
matching exit codes, stdout and all five service requests, including the captured session ID.
Times measure process launch through exit, including input, preflight and replies, **not**
Word, desktop or model work. After one excluded warm-up pair, launch order alternated
over 24 pairs. These local figures are not performance guarantees.

| Launcher | Median | p95 (nearest rank) |
| --- | ---: | ---: |
| `wordcli` | 320.17 ms | 370.01 ms |
| `wordcli-fast` | 88.53 ms | 116.99 ms |

To run the native routing, fallback and parity tests without installing tools, from the
repository root with both projects already restored:

```powershell
Push-Location src\WordMcp.CLI.Native
dotnet publish -c Release -r win-x64 --no-restore -o ..\..\tests\WordMcp.CLI.Tests\bin\Release\net9.0-windows
Pop-Location
dotnet test tests\WordMcp.CLI.Tests\WordMcp.CLI.Tests.csproj -c Release --no-restore --filter 'FullyQualifiedName~NativeTransportTests' --logger 'console;verbosity=detailed'
```
