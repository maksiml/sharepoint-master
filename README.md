# sharepoint-master

A command line utility for Windows that lets people and AI agents retrieve content from Microsoft SharePoint by automating Microsoft Edge. Phase 1: the transcript of a meeting recording.

Design, findings and open questions: [documentation/Design.md](documentation/Design.md).

## Requirements

- Windows 10 or 11 with Microsoft Edge.
- .NET 10 SDK to build; .NET 10 runtime to run.
- A machine signed in to the organisation (joined to Entra ID), so that Edge signs in by itself. Otherwise, run `spm auth login` once.

## Build

```
dotnet build
dotnet test
dotnet publish src/SharePointMaster.Cli -c Release -r win-x64 --self-contained false -o publish
```

The executable is `spm.exe`. It needs the files next to it; copy the whole folder.

## Use

```
spm transcript "<address of the recording>"                 Markdown on standard output
spm transcript "<address>" --json                           JSON on standard output
spm transcript "<address>" --format vtt --out meeting.vtt   WebVTT to a file
spm auth status --url "<address>"                           does sign-in work?
spm --help
```

The address is the one in the browser when the recording plays (`…/_layouts/15/stream.aspx?id=…`). Quote it.

## For agents

- The transcript is on standard output; logs (`--verbose`) and errors are on standard error.
- With `--json`, results and errors are JSON on standard output. An error is `{ "error": { "code": "…", "message": "…" } }`.
- No command prompts or opens a window, except `auth login`.
- Runs can be started in parallel.

| Exit code | Name | Meaning |
| --- | --- | --- |
| 0 | `ok` | Success. |
| 1 | `error` | Unexpected failure. |
| 2 | `usage` | Invalid arguments. |
| 3 | `auth_required` | A person must run `spm auth login`. |
| 4 | `access_denied` | The recording does not exist, or the user may not view it. |
| 5 | `no_transcript` | The recording has no transcript. |
| 6 | `timeout` | The page or the transcript did not load in time. |
| 7 | `busy` | Another `spm` process holds the stored browser profile. |

## Data on the machine

Everything the utility keeps is under `%LOCALAPPDATA%\SharePointMaster`: the stored session after `auth login`, and the captures of `spm probe`. Transcripts go only where you direct them.
