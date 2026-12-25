# Design

A small command line utility for Windows that lets people and AI agents retrieve content from Microsoft SharePoint sites by automating a browser.

This document covers phase 1: retrieving the transcript of one meeting recording, given its URL. Documents, video files and discovery of recordings are later phases. Microsoft Graph and Teams-specific content (chat, attendance) are out of scope.

Status: draft. A first test against the real tenant is recorded under [Findings](#findings). Items still marked **Unverified** are assumptions that the `probe` command (see [Discovery](#discovery-probe)) must confirm before the extractor is built.

## Overview

The utility drives the installed Microsoft Edge through Playwright for .NET. The browser has two jobs:

1. **Sign-in.** On an Entra-joined machine Edge signs in silently with the Windows account, headless, with no stored session. Where that does not work, a person signs in once in a visible window and the session is kept in a dedicated browser profile.
2. **Loading the recording page.** The Stream player on that page shows the transcript in a pane. The utility reads it from the page, in one of two ways described under [Transcript extraction](#transcript-extraction).

```
 CLI (System.CommandLine)
   |
   +-- auth login / status / logout ---> BrowserSession ---> Edge (visible)
   |
   +-- probe <url> ---------------------> BrowserSession ---> Edge (headless)
   |                                         |
   +-- transcript <url> ----------------> TranscriptExtractor
                                             |  1. DOM scroll
                                             |  2. network capture (fallback)
                                             v
                                          Transcript model
                                             |
                                          Formatter: json | vtt | md
```

## Technology

| Choice                 | Reason                                                                                          |
| ---------------------- | ----------------------------------------------------------------------------------------------- |
| .NET 10, C#            | Preferred platform; current LTS, SDK present on the development machine.                        |
| `Microsoft.Playwright` | Maintained by Microsoft, first-class .NET API, drives installed Edge with `Channel = "msedge"`. |
| `System.CommandLine`   | Standard parser for .NET tools: help, validation, completions.                                  |
| `System.Text.Json`     | JSON output and payload parsing, no extra dependency.                                           |
| xUnit                  | Unit tests for parsing and formatting.                                                          |

## Solution layout

```
src/
  SharePointMaster.Cli/          entry point, commands, exit codes, output
  SharePointMaster.Core/         browser session, extraction, model, formatters
tests/
  SharePointMaster.Tests/        parser and formatter tests, sanitised fixtures
documentation/
```

Executable name: `spm` (working name).

## Command line interface

```
spm auth login   [--url <site>]
spm auth status  [--url <site>]
spm auth logout
spm transcript <url> [--format json|vtt|md] [--out <file>] [--timeout <seconds>]
spm probe <url>      [--out <dir>]
```

Global options: `--json` (machine-readable result and errors), `--verbose`, `--headed` (debugging only; shows the browser).

### Output rules

- Standard output carries only the requested data: the transcript, or the JSON result of the command.
- Standard error carries logs and progress.
- With `--json`, an error is one JSON object on standard output, and the exit code is still set:

```json
{ "error": { "code": "auth_required", "message": "No valid session. Run: spm auth login" } }
```

### Exit codes

| Code | Name            | Meaning                                                                                              |
| ---- | --------------- | ---------------------------------------------------------------------------------------------------- |
| 0    | `ok`            | Success.                                                                                             |
| 1    | `error`         | Unexpected failure.                                                                                  |
| 2    | `usage`         | Invalid arguments.                                                                                   |
| 3    | `auth_required` | Silent sign-in did not succeed and there is no valid stored session. A person must run `auth login`. |
| 4    | `access_denied` | The signed-in user cannot open the recording.                                                        |
| 5    | `no_transcript` | The recording has no transcript, or it is not shown to this user.                                    |
| 6    | `timeout`       | The page or the transcript did not load in time.                                                     |
| 7    | `busy`          | Another `spm` process holds the stored browser profile. Cannot occur in silent sign-in mode.         |

An agent can act on these without parsing text: on 3 it asks its user to sign in, on 5 it moves on.

## Browser session

The utility never uses the user's everyday Edge profile, so it never touches their tabs, history or extensions. It has two sign-in modes.

### Silent sign-in (default)

On a machine that is joined to Entra ID and holds a primary refresh token, Edge presents the Windows account to the sign-in page by itself. In the cases tested so far, headless sign-in worked; see [Findings](#findings).

- Each run starts headless Edge with a new, empty profile in a temporary directory, and deletes it afterwards.
- Navigation passes once through `login.microsoftonline.com` and returns to SharePoint signed in. No prompt, no stored session.
- Because every run has its own profile, runs do not block each other. Agents may call the utility in parallel.

### Stored session (fallback)

For machines where silent sign-in stops at the sign-in page: a device that is not joined, an account other than the Windows account, or a policy that demands interaction.

- **`auth login`.** Opens Edge visibly with a dedicated profile at `%LOCALAPPDATA%\SharePointMaster\profile`, and waits until the browser lands on a SharePoint page in a signed-in state, or the user closes the window.
- **Later runs.** If that profile exists, commands launch it headless instead of a temporary one.
- **One process at a time.** Chromium locks its profile directory. A named mutex serialises `spm` processes in this mode; a process that cannot get it within a short wait exits with `busy`.
- **`auth logout`.** Deletes the profile directory, which returns the utility to silent sign-in.

### Choosing the mode

1. Stored profile exists: use it.
2. Otherwise: silent sign-in.
3. In both modes, if navigation settles on a sign-in host instead of SharePoint, the command stops with `auth_required`.

`auth status` reports which mode is in effect, and whether a test navigation ends signed in.

### Risks

- **Sign-in policy.** Headless sign-in with a new, empty profile worked in the cases tested so far. An organisation's sign-in policy may not allow it. If the stored session is rejected as well, the alternatives are: attach to the user's running Edge over the DevTools protocol, or launch with their real profile. Both are more intrusive and are deliberately not the starting point.
- **Headless detection.** Sign-in pages occasionally treat headless browsers differently. Mitigation: Edge's current headless mode is the full browser without a window; `--headed` exists as an escape hatch.

## Transcript extraction

### Strategy 1: DOM scroll (primary)

The extractor reads the transcript from the transcript pane of the player, the same text a person sees.

1. Wait for the player, then for the transcript pane. In the test the pane was open by default; if it is closed, open it with the Transcript button.
2. Read the entries that are rendered: speaker, time and text.
3. Scroll the pane by somewhat less than its height, wait for the list to settle, and read again.
4. Stop when the end of the list is reached and a further scroll yields no new entries.
5. Remove duplicates that come from overlapping scroll steps, and put the entries in order.

Points to settle with the probe:

- **Unverified:** that the pane is a virtualised list, in which only the entries near the visible area exist in the DOM. The design assumes so; if all entries are in the DOM at once, steps 3 to 5 fall away.
- **Unverified:** the selectors for the pane, an entry, its speaker, time and text, and which attribute identifies an entry for removing duplicates. If there is none, the key is the time plus the text.
- **Known limit:** the pane shows a start time such as `0:22` for a group of entries by one speaker, and no end time. Entries within a group may carry no time of their own. The model therefore allows a missing end time, and the times are less fine than in a WebVTT file.
- The pane also contains rows that are not speech, such as "started transcription" and the notice that the content is AI-generated. These are skipped.

Selectors depend on a page that Microsoft may change. They live in one class so that they can be fixed in one place, and the extractor fails with a clear message naming the selector that matched nothing.

### Strategy 2: network capture (fallback)

Used when the pane cannot be read: a selector matches nothing, or the scroll ends without entries although a transcript exists.

The player requests the transcript from SharePoint when the page loads. The extractor registers a response listener before navigation, and keeps the body of the matching response in case it is needed.

- **Verified:** on page load the player requests `…/_api_cached/v2.1/drives/{driveId}/items/{itemId}/cdnmedia/transcripts`, and gets status 200 in a headless session. The listener matches on `/transcripts` in the path of a `v2.1/drives/…/items/…` address.
- **Unverified:** what that response contains. It may be the transcript itself, or a list of transcripts with a further address for the content. The body is expected to be JSON with entries of speaker, start offset, end offset and text, or WebVTT.
- A recording may have several transcripts (languages). The pane shows one; phase 1 takes that one.

The JSON result names the strategy that produced the transcript, so that a caller can tell which one it got.

### Failure mapping

| Observation | Exit code |
| --- | --- |
| Redirect to the sign-in host | `auth_required` |
| Access-denied page | `access_denied` |
| Player loaded, no transcript pane or Transcript button, and no transcript response | `no_transcript` |
| Nothing conclusive before `--timeout` | `timeout` |

## Data model

```csharp
record Transcript(
    string SourceUrl,
    string? Title,
    string? Language,
    IReadOnlyList<TranscriptEntry> Entries);

record TranscriptEntry(
    string? Id,
    string? Speaker,
    TimeSpan Start,
    TimeSpan? End,
    string Text);
```

`End` is absent when the transcript comes from the pane, which shows no end times. `Start` is then the time of the speaker group the entry belongs to.

## Output formats

- **json.** The model as is, times as `hh:mm:ss.fff`. Stable field names; additions only.
- **vtt.** Standard WebVTT, speaker in a `<v Name>` voice tag. WebVTT requires an end time; where the source has none, the start of the next entry is used.
- **md.** For reading and for language models. Consecutive entries of one speaker are merged into a paragraph, headed by the speaker and the start time:

```markdown
# Weekly sync

**Anna Example** [00:03:12]
We agreed to move the release by a week. The reason is the open defect in billing.

**Ben Example** [00:03:41]
Understood.
```

## Discovery (`probe`)

A diagnostic command, built before the extractor. It opens a recording, and writes to a local directory:

- the HTML of the transcript pane, before and after one scroll step, to settle the selectors and whether the list is virtualised,
- the number of entries in the DOM against the height of the list,
- a list of all requests whose address or content type suggests transcript data, and the bodies of those responses,
- a HAR file of the page load,
- a screenshot and the outcome of the sign-in check.

One run against a real recording answers the unverified points above. Its output contains meeting content, so its default directory is under `%LOCALAPPDATA%\SharePointMaster\probe`, outside the repository.

## Privacy and security

- Transcripts go only where the user directs them: standard output or the named file.
- The profile directory holds session cookies. It is in the user's profile, protected by Windows file permissions, and removed by `auth logout`.
- No telemetry. The only network traffic is the browser talking to Microsoft's sign-in and the SharePoint site.
- Test fixtures are synthetic or sanitised. Real transcripts and probe captures are never committed.
- The utility reads what the session is shown and nothing else. It does not work around access restrictions.

## Testing

- **Unit tests:** removal of duplicates and ordering of scroll batches, the payload parser, and the three formatters, against fixtures.
- **Manual acceptance:** `transcript` on each mock recording; compare the text with its control transcript (`*.control.vtt`). The 30-minute recording is the test that scrolling reaches the end.
- Automated end-to-end tests against a live tenant are not planned.

## Findings

### 2026-12-24: headless sign-in test

**Question.** Does headless Edge reach a recording without a separate login?

**Setup.**
- Machine: Windows 11, signed in with an organisation account.
- Browser: installed Edge, driven by Playwright (`channel: msedge`), headless, with a new, empty profile directory.
- Target: the recording page (`stream.aspx`) of Mock 01 from `MockRecordings.csv`, in the OneDrive of the signed-in account.
- The test used a throwaway Node script. Playwright for .NET uses the same driver, so the result carries over.

**Result.**
- Headless sign-in worked: navigation passed through the sign-in page once and returned to the recording page, signed in, without a separate login.
- The player loaded: page title is the recording name, one `video` element is present, and the transcript pane is open and shows text.
- The player requested the transcript from `…/_api_cached/v2.1/drives/{driveId}/items/{itemId}/cdnmedia/transcripts` (status 200), after reading the item from `…/_api/v2.1/drives/{driveId}/items/{itemId}`.

**Consequences for the design.**
- Silent sign-in is the default mode; `auth login` is a fallback.
- A temporary profile per run is enough, so runs need not be serialised.
- The transcript pane renders in a headless session, so reading it from the DOM is possible.
- Network capture is viable as well. It was later made the fallback, by decision and not because of a finding.

**Not covered.**
- The account owns the recording (the pane offers Download). The case that motivates the project, a user who may view but not download, is untested.
- One machine. Other machines and sign-in configurations are untested.
- One recording (Mock 01, 5 minutes). Mock 02 (30 minutes) was not opened.
- The body of the transcript response was not read.

## Build order

1. Solution scaffold, CLI skeleton, exit codes, output rules.
2. `BrowserSession` with silent sign-in, and `auth status`.
3. `probe`. Run against the mock recordings; record the selectors and the behaviour of the list in this document.
4. `TranscriptExtractor` (DOM scroll), model, formatters, tests. The mock recordings have control transcripts (`*.control.vtt`) to compare against.
5. Stored-session fallback: `auth login`, `auth logout`.
6. Network capture fallback.

## Open questions

1. Does a user who may view but not download a recording see the same transcript pane?
2. Selectors and structure of the transcript pane; whether entries within a speaker group carry their own time (answered by `probe`).
3. Does silent sign-in hold in other environments?
4. Packaging: Playwright for .NET ships a driver next to the executable, so a true single-file publish may not be possible; a self-contained folder is the fallback. Either is acceptable, as long as no installer is needed.
5. Final name of the executable.
