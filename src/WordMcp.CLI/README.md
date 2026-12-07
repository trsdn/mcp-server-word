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

Commands print one JSON object to stdout. Errors have `success: false` and use a non-zero exit
code. `--output` / `-o` writes JSON to a file; for screenshot output it decodes the returned
Base64 image instead.
