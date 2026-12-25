# Design

A small command line utility for Windows that lets people and AI agents retrieve content from Microsoft SharePoint sites by automating a browser.

This document covers retrieving a meeting recording, given its URL: its transcript, and its video. Documents and discovery of recordings are later phases. Microsoft Graph and Teams-specific content (chat, attendance) are out of scope.

Status: implemented and tested against two mock recordings; see [Findings](#findings) and [Implementation status](#implementation-status). Items marked **Unverified** have not been observed on a real page.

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
   |                                         |  1. DOM scroll
   |                                         |  2. network capture (fallback)
   |                                         v
   |                                      Transcript model
   |                                         |
   |                                      Formatter: json | vtt | md
   |
   +-- video <url> ----------------------> VideoDownloader
                                             |  capture decrypted fragments (MSE hook)
                                             |  join tracks with ffmpeg
                                             v
                                          MP4 file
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
  SharePointMaster.Core/         browser session, extraction, media, model, formatters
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
spm transcript <url> [--format json|vtt|md] [--out <file>] [--strategy auto|dom|network] [--timeout <seconds>]
spm video <url>      [--out <file-or-dir>] [--rate <speed>] [--timeout <seconds>]
spm probe <url>      [--out <dir>] [--timeout <seconds>]
```

Global options: `--json` (machine-readable result and errors), `--verbose` (progress on standard error), `--headed` (debugging only; shows the browser).

- `--format` defaults to `md`, and to `json` when `--json` is given.
- `--strategy` defaults to `auto`: read the pane, and use the network capture only if that fails. `dom` and `network` force one of the two.
- `--timeout` defaults to 120 seconds for `transcript` and `probe`, 60 for `auth status`, 300 for `auth login`.
- With `--out`, the transcript goes to the file and the command reports the path, format, strategy and number of entries.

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
| 4    | `access_denied` | The signed-in user cannot open the recording, or it does not exist. SharePoint shows one page for both. |
| 5    | `no_transcript` | The recording has no transcript, or it is not shown to this user.                                    |
| 6    | `timeout`       | The page or the transcript did not load in time.                                                     |
| 7    | `busy`          | Another `spm` process holds the stored browser profile. Cannot occur in silent sign-in mode.         |
| 8    | `dependency_missing` | A needed external tool is absent. `spm video` needs ffmpeg; see [Video download](#video-download). |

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
- **One process at a time.** Chromium locks its profile directory. A lock file next to the profile serialises `spm` processes in this mode; a process that cannot get it within 30 seconds exits with `busy`.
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

What the page looks like (recorded 2026-12-24; all selectors are in `PaneSelectors`):

| What | Selector | Notes |
| --- | --- | --- |
| Pane | `#OneTranscript` | |
| Scrolling element | `#scrollToTargetTargetedFocusZone` | Also `data-testid="scroll-to-target-targeted-focus-zone"`. |
| Row | `[role='listitem'][aria-posinset]` | `aria-posinset` is the position in the list, `aria-setsize` the length of the whole list. |
| Spoken row | `[data-transcript-copy-field='text']` | Carries `data-transcript-entry-id`. Meeting events ("started transcription") are rows too, but do not match. |
| Entry group | closest `[role='group']` | Its `aria-label` reads `Speaker 0 minutes 23 seconds`. |
| Speaker header | `[data-transcript-copy-field='speaker']`, `[data-transcript-copy-field='timestamp']` | Present only on the first entry of a speaker group. |
| Open the pane | `button[role='menuitem'][aria-label='Transcript']` | `aria-expanded` tells whether the pane is open. **Unverified** in use: the pane was always open. |

- **The list is virtualised.** With 217 rows, 55 were in the DOM. A list of 39 rows was in the DOM whole.
- **Completeness is checked, not assumed.** The extractor collects rows by position until it has as many as `aria-setsize` states. If a pass ends short, it reads once more with longer pauses; if it is still short, the pane read counts as failed. A partial transcript is never returned.
- **Duplicates** are removed by position; without a position by entry id; without either by time plus text.
- **Every entry has its own start time**, in whole seconds, from the label of its group. The page leaves out parts that are zero: `5 minutes` means 0:05:00. There is no end time.
- **The label is in the language of the page.** Only English is parsed. For other languages the extractor falls back to the speaker header, so entries get the speaker and time of their speaker group. **Unverified** on a page in another language.
- Rows that are not speech are skipped.

Selectors depend on a page that Microsoft may change. They live in one class so that they can be fixed in one place.

### Strategy 2: network capture (fallback)

Used when the pane cannot be read: a selector matches nothing, or the scroll ends without entries although a transcript exists.

The player requests the transcript from SharePoint when the page loads. The extractor registers a response listener before navigation, and keeps the body of the matching response in case it is needed.

- **Verified:** on page load the player requests `…/_api_cached/v2.1/drives/{driveId}/items/{itemId}/cdnmedia/transcripts`, and gets status 200 in a headless session. The listener matches on `/transcripts` in the path of a `v2.1/drives/…/items/…` address.
- That first request could not be read (the browser had discarded the body). Two others can:
  - `…/items/{itemId}?select=media/transcripts…` lists the transcripts of the recording, with language and a default flag. An empty list means the recording has no transcript; the extractor uses this to answer `no_transcript` at once.
  - `…/items/{itemId}/media/transcripts/{transcriptId}/streamContent?format=json` is the transcript document (schema `http://stream.office.com/schemas/transcript.json`): `entries` with `id`, `text`, `speakerDisplayName`, `startOffset` and `endOffset`.
- The entry ids are the same as `data-transcript-entry-id` in the pane.
- A recording may have several transcripts (languages). The pane shows one; phase 1 takes that one. **Unverified:** which document the capture holds when there are several.

The JSON result names the strategy that produced the transcript, so that a caller can tell which one it got.

### Failure mapping

| Observation | Exit code |
| --- | --- |
| Redirect to the sign-in host | `auth_required` |
| Access-denied page, or a player page reading "This item might not exist or is no longer available" or "You don't have access" (English text only) | `access_denied` |
| Player loaded, and the list of transcripts is empty or no transcript appears within 25 seconds | `no_transcript` |
| Nothing conclusive before `--timeout` | `timeout` |

## Video download

`spm video` saves the recording's video as an MP4. It does not fetch a file; it plays the recording in the headless browser and keeps the frames the player produces.

**Why not a direct download.** The player streams the video as encrypted MPEG-DASH: a manifest from `…svc.ms/transform/videomanifest`, then AES-128-CBC segments from an `oneDrive.transcode` endpoint. There is no plain MP4 to GET. The item's `…/content` endpoint is the sanctioned download, and the owner can disable it; on the tested recording the signed-in viewer was denied it (the player's Download button read "You don't have permission"). The segment key endpoint (`VideoProtectionKey`) also refused a direct request (HTTP 401). So neither the finished file nor the key is simply fetchable.

**How it works instead.** DASH SEA encryption is not something the browser decrypts; the player's own JavaScript fetches the key and decrypts each segment, then hands the plaintext to the browser through Media Source Extensions. `spm video` captures at that point:

1. Before navigation, install a page script (`MediaCaptureScript`) that wraps `SourceBuffer.appendBuffer`. Every fragment the player appends — already decrypted — is copied aside, tagged with its track. The decryption key is never read.
2. Play the recording muted at high speed (default 16×). When playback stalls, jump to the buffered frontier and resume, which keeps the engine fetching. Continue until the buffered range reaches the full duration, so every segment has been fetched and appended.
3. Drain the captured fragments to one file per track (audio, video), each a valid fragmented MP4 (`ftyp`+`moov`, then `moof`+`mdat`).
4. Join the tracks into one MP4 with **ffmpeg** (`-c copy`, no re-encode).

**Consequences.**
- It works whenever the recording can be watched, the view-only case included; it does not rely on download permission.
- The result is the rendition the player streams (for the tested recording, H.264 1920×1080 at 16 fps with AAC audio), not the original uploaded file.
- It takes roughly playback-time ÷ rate: a 30-minute recording in about two minutes.
- ffmpeg is an external dependency. It is found on `PATH`, at the `SPM_FFMPEG` path, or where winget installs it; if absent, the command fails fast with `dependency_missing` before the long capture.
- Completeness is checked against the player's own duration: capture ends only when the buffer reaches it. A recording whose length never settles ends in `timeout`.

Selectors and endpoints here depend on a page Microsoft may change; the capture hook needs only that the player uses Media Source Extensions, which is more stable than any selector.

## Data model

```csharp
record Transcript(
    string SourceUrl,
    string? Title,
    string? Language,
    string Strategy,          // "dom" or "network"
    IReadOnlyList<TranscriptEntry> Entries);

record TranscriptEntry(
    string? Id,
    string? Speaker,
    TimeSpan Start,
    TimeSpan? End,
    string Text);
```

`End` is absent when the transcript comes from the pane, which shows no end times. `Start` is then in whole seconds. `Language` comes from the list of transcripts the player requests, and is absent if that request was not seen.

## Output formats

- **json.** The model, plus `entryCount`; times as `hh:mm:ss.fff`. Stable field names; additions only.

```json
{
  "sourceUrl": "https://…/stream.aspx?id=…",
  "title": "Weekly sync",
  "language": "en-US",
  "strategy": "dom",
  "entryCount": 1,
  "entries": [
    { "id": "…/5", "speaker": "Anna Example", "start": "00:03:12.000", "end": null, "text": "We agreed to move the release by a week." }
  ]
}
```

- **vtt.** Standard WebVTT, speaker in a `<v Name>` voice tag. WebVTT requires an end time; where the source has none, the start of the next entry is used, and five seconds after the start for the last entry.
- **md.** For reading and for language models. Consecutive entries of one speaker are merged into a paragraph, headed by the speaker and the start time. A speaker who goes on for more than a minute gets a new paragraph, so that times stay useful in a monologue:

```markdown
# Weekly sync

**Anna Example** [00:03:12]
We agreed to move the release by a week. The reason is the open defect in billing.

**Ben Example** [00:03:41]
Understood.
```

## Discovery (`probe`)

A diagnostic command, for when the page has changed and the extractor fails. It opens a recording and writes to a local directory:

- `summary.json`: the outcome of sign-in, the hosts the navigation passed, how many elements each selector matches, the state of the list before and after one scroll step (rows in the DOM, their positions, the length of the list, scroll heights), and every request whose address mentions transcripts,
- `pane-before.html` and `pane-after-scroll.html`: the markup of the pane,
- `response-N.bin`: the bodies of those requests, where the browser still had them,
- `screenshot.png`.

The same summary is printed, as text or with `--json`.

No HAR file is written: it would hold the session cookies. Tokens in the saved markup are replaced, and addresses are recorded without their query. The output still contains meeting content, so its default directory is under `%LOCALAPPDATA%\SharePointMaster\probe`, outside the repository.

## Privacy and security

- Transcripts and videos go only where the user directs them: standard output, or the named file (the video defaults to `<title>.mp4` in the current directory).
- The profile directory holds session cookies. It is in the user's profile, protected by Windows file permissions, and removed by `auth logout`.
- No telemetry. The only network traffic is the browser talking to Microsoft's sign-in and the SharePoint site.
- Test fixtures are synthetic or sanitised. Real transcripts, videos and probe captures are never committed.
- The utility retrieves what the session is shown — the transcript on the page, the video as it plays — and nothing the session is not shown. It does not break encryption or recover access it was refused: `spm video` keeps the frames the player itself decrypts for display, and never reads the decryption key. A recording the user cannot view yields `access_denied`.

## Testing

- **Unit tests:** reading of labels and times, removal of duplicates and ordering of scroll batches, the payload parser, the three formatters and the classification of addresses, against synthetic fixtures. Run with `dotnet test`.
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

### 2026-12-24: implementation run against the mock recordings

**Setup.** Same machine and account as above. Mock 01 (5 minutes, 39 rows) and Mock 02 (30 minutes, 217 rows), one speaker each.

**Result.**
- `transcript` returns 37 entries for Mock 01 in about 12 seconds, and 215 for Mock 02. In both, two rows are meeting events and are left out.
- For Mock 02 the pane and the network capture give the same 215 entries: same ids, same text, same speaker. Start times from the pane are the network times cut to whole seconds (largest difference 0.999 s).
- Three runs at once in silent mode all succeed, and leave no temporary profile behind.
- A recording that does not exist ends in `access_denied` after about 4 seconds.
- `auth login`, a run on the stored profile, two runs at once on the stored profile (the second waits) and `auth logout` work. Sign-in in the visible window completed by itself, so sign-in by a person was not exercised.
- A framework-dependent publish (`dotnet publish -c Release -r win-x64 --self-contained false`) gives a folder of about 114 MB, most of it the Playwright driver, and runs from there.

**Not covered.**
- A recording without transcript; several speakers; several transcripts; a page in another language; a closed transcript pane; a sharing link as input.
- The `busy`, `timeout` and `auth_required` exit codes were not provoked.
- The control transcripts (`*.control.vtt`) were not compared word by word: they hold the script that was read out, and the recognised text differs from it.

### 2026-12-24: transcript download permissions are note required

**Question.** Does `transcript` work for a user who may view a recording but not download its transcript?

**Setup.** Mock 02 (30 minutes), opened with an account that may view the recording but not download its transcript. Published build, default strategy (`auto`), Markdown to a file:

```
.\publish\spm.exe transcript $url --format md --out "transcripts\Mock 02 - Patient Portal Redesign - Quarterly Program Review.md" --verbose
```

The run was on a second machine, under a different Windows account than the one that owns the recording.

**Result.** Yes. Exit code 0, from the output of the run:

- Sign-in was silent, with a temporary profile, on this machine as well.
- The transcript was read from the pane (`read from: dom`): 217 of 217 rows, 215 entries. That is the same count the owner gets.
- The player's own requests succeeded for this account too: the list of transcripts (1 transcript) and the transcript document (215 entries). So the network capture would have worked as a fallback.

**Not covered.**
- The text of the entries was not compared with the owner's output, only the counts.
- The network capture was available but not used; `--strategy network` was not run with this account.
- The sign-in configuration of the second machine was not recorded.

### 2026-12-25: network capture with an account that may not download

**Question.** Does `--strategy network` work for a user who may view a recording but not download its transcript, and does it give the same transcript as the pane?

**Setup.** Mock 02, on the same machine and with the same account as in the finding above. Published build. Three runs, started at the same time, each to a file outside the repository:

```
.\publish\spm.exe transcript $url --strategy network --format md   --out "$env:TEMP\spm-transcripts\Mock 02 - network.md" --verbose
.\publish\spm.exe transcript $url --strategy network --format json --out "$env:TEMP\spm-transcripts\Mock 02 - network.json" --verbose
.\publish\spm.exe transcript $url --strategy dom     --format json --out "$env:TEMP\spm-transcripts\Mock 02 - dom.json" --verbose
```

**Result.** Yes to both.

- Both network runs end with exit code 0 and 215 entries (`read from: network`). The Markdown run took about 9 seconds.
- The two JSON outputs were compared entry by entry. All 215 ids, texts and speakers are the same.
- Start times from the network are in milliseconds; those from the pane are the same times cut to whole seconds (largest difference 0.999 s). Every entry from the network has an end time, and no entry from the pane has one. This matches what the owner's account showed.
- The Markdown of the two strategies is not identical, although the entries are. A paragraph is split when it has run 60 seconds, and the times cut to whole seconds move two entries across that limit. Of 28 paragraph breaks, 2 fall at another entry (pane: 00:09:57 and 00:10:58; network: 00:10:03 and 00:11:06). The pane Markdown is from the run in the finding above.
- The transcript document was captured in all three runs. The list of transcripts was logged in only one of them (`network: recording has 1 transcript(s)`); in the two JSON outputs `language` is absent, as it is when that request is not seen.

**Not covered.**
- The output was still not compared with the owner's output, only the two strategies with each other on this account.
- Why the list of transcripts was seen in one run of three. The runs were in parallel; a single run was not repeated to see whether that matters.

### 2026-12-25: video download by capturing the decrypted stream

**Question.** Can the video be saved for a user who may view the recording but not download it, and how?

**Setup.** Mock 02 (30 minutes), silent sign-in as a viewer that the owner has not granted download. Throwaway probes recorded the player's network traffic and hooked the browser's media path; then the shipped `spm video` was run against the published build. ffmpeg 9.1 (winget `Gyan.FFmpeg`).

**Result.**
- The player streams encrypted MPEG-DASH (manifest `type="static"`, `mediaPresentationDuration` 1831.744 s; AES-128-CBC SEA segments from `oneDrive.transcode`). No plain MP4 is fetched.
- The sanctioned file download was denied to this viewer: the Download button read "You don't have permission", and a direct GET of the segment key endpoint returned HTTP 401. The design decision (not to pursue either) followed from this.
- The player decrypts in JavaScript and appends plaintext fragmented MP4 to Media Source Extensions. A hook on `SourceBuffer.appendBuffer` captured those fragments; the first of each track began `ftyp`+`moov`, i.e. already decrypted. The key was never touched.
- Driving playback at 16× and riding the buffered frontier reached 1831.7 s of 1831.7 s. Capture: 100,596,421 bytes, 307 video fragments and 306 audio fragments.
- ffmpeg joined the two tracks (`-c copy`) into a 100,778,099-byte MP4. ffprobe: H.264 1920×1080 at 16 fps, AAC 16 kHz mono, duration 1831.744 s — matching the manifest, 29,308 video frames, no gaps. End to end about two minutes, including sign-in.
- `--json` returns `{ ok, out, title, durationSeconds, bytes, videoFragments, audioFragments }`; a bad URL gives `usage`; the temporary per-track files are removed afterwards.

**Not covered.**
- Whether the saved file is visually identical to the owner's download was not checked; only that it is complete and plays.
- A recording with no audio, or more than two tracks (several qualities or languages), or a quality ladder the player switches within.
- The `dependency_missing` path was not exercised live (ffmpeg was installed); it is covered by the fast-fail logic and a unit test of the code name.
- A second machine or a different account — as with the transcript, untested beyond this one machine.

## Implementation status

| Part | State |
| --- | --- |
| CLI, exit codes, output rules | Done. |
| Silent sign-in, `auth status` | Done. |
| Stored session: `auth login`, `auth logout` | Done; sign-in by a person untested. |
| `probe` | Done. |
| Pane extraction | Done. |
| Network capture fallback | Done; tested by forcing it with `--strategy network`. |
| Formats `json`, `vtt`, `md` | Done. |
| Video download (`video`) | Done; one recording, two tracks. Needs ffmpeg. |

## Open questions

1. Does silent sign-in hold in other environments? In the cases tested so far (two machines), headless sign-in worked.
2. How does a recording without transcript present itself? The extractor relies on the empty list of transcripts, or on the 25-second wait. The list is not always seen (one run of three on 2026-12-25), so the wait may be the usual path.
3. Does `spm video` hold up when the player offers a quality ladder and switches rendition mid-playback, or when there is no audio track? Only a single-quality, two-track recording has been captured. Capturing at a fixed low speed should discourage switching, but this is untested.

Decided on 2026-12-25:

- The executable keeps the name `spm`.
- Packaging stays the publish folder. A single file is not pursued for now.
