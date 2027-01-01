# Design

A small command line utility for Windows that lets people and AI agents retrieve content from Microsoft SharePoint sites by automating a browser.

This document covers retrieving a meeting recording, given its URL: its transcript, its video, and a map of what the video shows when (people, slides, a demo, and each slide); and converting a Word document, given its URL, to Markdown with its pictures, notes and comments. Other document types and discovery of recordings are later phases. Microsoft Graph and Teams-specific content (chat, attendance) are out of scope.

Status: implemented and tested against twelve mock recordings; see [Findings](#findings) and [Implementation status](#implementation-status). Items marked **Unverified** have not been observed on a real page.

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
   |                                         |  capture decrypted fragments (MSE hook)
   |                                         |  join tracks with ffmpeg
   |                                         v
   |                                      MP4 file
   |                                         |
   +-- segments <url|file> --------------> VideoSegmenter (+ transcript, if any)
   |                                         |  frames from ffmpeg, two-stage classifier,
   |                                         |  slide detector, slide images
   |                                         v
   |                                      Formatter: json | vtt | md
   |
   +-- clip <url|file> ------------------> VideoDownloader, only the range (for an address)
   |                                         |  then ffmpeg: cut the time range
   |                                         v
   |                                      MP4 file
   |
   +-- doc <url> ------------------------> DocumentReader: scroll Word for the web, keep each page's
                                             |  HTML; note panel; comments pane
                                             v
                                          DocumentCapture --> WordHtmlParser --> DocumentModel
                                             |
                                          MarkdownWriter: <name>.md + images/
```

## Technology

| Choice                 | Reason                                                                                          |
| ---------------------- | ----------------------------------------------------------------------------------------------- |
| .NET 10, C#            | Preferred platform; current LTS, SDK present on the development machine.                        |
| `Microsoft.Playwright` | Maintained by Microsoft, first-class .NET API, drives installed Edge with `Channel = "msedge"`. |
| `System.CommandLine`   | Standard parser for .NET tools: help, validation, completions.                                  |
| `System.Text.Json`     | JSON output and payload parsing, no extra dependency.                                           |
| `AngleSharp`           | HTML parser for the pages Word for the web renders; reads them offline, so captures can be converted again. |
| xUnit                  | Unit tests for parsing and formatting.                                                          |

## Solution layout

```
src/
  SharePointMaster.Cli/          entry point, commands, exit codes, output
  SharePointMaster.Core/         browser session, extraction, media, segmentation, model, formatters
tests/
  SharePointMaster.Tests/        parser, formatter and segmentation tests, synthetic fixtures
tools/
  SharePointMaster.SegmentationEval/  scores segmentation against ground truth (not shipped)
  SharePointMaster.DocumentEval/      scores document conversion against the mock documents (not shipped)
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
spm segments <url|file> [--format json|vtt|md] [--out <file>] [--slides <dir>] [--transcript <file>]
                        [--video <file>] [--no-transcript] [--timeout <seconds>]
spm clip <url|file>  --from <time> --to <time> --out <file> [--copy] [--timeout <seconds>]
spm doc <url>        [--out <dir>] [--no-comments] [--no-images] [--infer-headings] [--save-capture <file>] [--timeout <seconds>]
spm probe <url>      [--out <dir>] [--timeout <seconds>]
```

Global options: `--json` (machine-readable result and errors), `--verbose` (progress on standard error), `--headed` (debugging only; shows the browser).

- `--format` defaults to `md`, and to `json` when `--json` is given.
- `--strategy` defaults to `auto`: read the pane, and use the network capture only if that fails. `dom` and `network` force one of the two.
- `--timeout` defaults to 120 seconds for `transcript` and `probe`, 60 for `auth status`, 300 for `auth login`, 600 for `video`, `clip` and `doc`, and 1800 for `segments` (which downloads the video first when given an address).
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
| 4    | `access_denied` | The signed-in user cannot open the recording or document, or it does not exist. SharePoint shows one page for both. |
| 5    | `no_transcript` | The recording has no transcript, or it is not shown to this user.                                    |
| 6    | `timeout`       | The page or the transcript did not load in time.                                                     |
| 7    | `busy`          | Another `spm` process holds the stored browser profile. Cannot occur in silent sign-in mode.         |
| 8    | `dependency_missing` | A needed external tool is absent. `video`, `segments` and `clip` need ffmpeg; see [Video download](#video-download). |
| 9    | `incomplete`    | `doc` wrote the Markdown, but the document was not read completely: fewer words than Word counts, or pages Word had not filled in. Retrying can help. |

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

1. Wait for the player, then for the transcript pane. In the recorded tenant the pane opens by default; in another it opened closed, and then the player does not even fetch the transcript. If the pane is closed, open it with the Transcript button (see [Opening the pane](#opening-the-pane)).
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
| Open the pane | role and exact accessible name `Transcript` | Verified here (2026-12-28): `button[role='menuitem'][aria-label='Transcript']`, with `aria-expanded` `true` or `false`, the same markup in both states. In another tenant that selector matched nothing; see [Opening the pane](#opening-the-pane). |

- **The list is virtualised.** With 217 rows, 55 were in the DOM. A list of 39 rows was in the DOM whole.
- **Completeness is checked, not assumed.** The extractor collects rows by position until it has as many as `aria-setsize` states. If a pass ends short, it reads once more with longer pauses; if it is still short, the pane read counts as failed. A partial transcript is never returned.
- **Duplicates** are removed by position; without a position by entry id; without either by time plus text.
- **Every entry has its own start time**, in whole seconds, from the label of its group. The page leaves out parts that are zero: `5 minutes` means 0:05:00. There is no end time.
- **The label is in the language of the page.** Only English is parsed. For other languages the extractor falls back to the speaker header, so entries get the speaker and time of their speaker group. **Unverified** on a page in another language.
- Rows that are not speech are skipped.

Selectors depend on a page that Microsoft may change. They live in one class so that they can be fixed in one place.

### Opening the pane

The Transcript button is found by role and accessible name rather than by one CSS selector: any element with a button-like role (menu item, button, tab, menu item checkbox or radio, switch, checkbox) named exactly `Transcript`, visible and outside the pane. The exact name leaves out the pane's "Close Transcript" button and its "Transcript" heading. (`PaneOpener`.)

- **Open or closed.** A closed pane may stay in the page, hidden — in the recorded tenant `#OneTranscript` and its rows are still there after the pane is closed — so the pane counts as open only when it is **visible**, and the list counts as ready only when it is visible too. Otherwise the button's own toggle state decides (`aria-expanded`, `aria-pressed`, `aria-selected` or `aria-checked`), and only a closed pane is clicked.
- **Clicks.** The button is looked for every 1.5 seconds once the player has loaded, whatever the strategy (a closed pane also means no transcript request for the network capture). After a click, the next is at least 6 seconds later, and there are at most three, so that a pane still rendering is not clicked closed again.
- **Logging.** `--verbose` says when the pane was opened, and with what element; if no button turns up within 5 seconds of the player, it says so once.
- Verified here by closing the pane from a page script as soon as it showed, before the extractor looked: the extractor reopened it and read the full list in 6 seconds. With the button's role and name also stripped, it failed with the error below.

### Strategy 2: network capture (fallback)

Used when the pane cannot be read: a selector matches nothing, or the scroll ends without entries although a transcript exists.

The player requests the transcript from SharePoint when the page loads, **if the pane is open**. With the pane closed it requests only the list of transcripts, not the document; so this fallback, too, depends on opening the pane. The extractor registers a response listener before navigation, and keeps the body of the matching response in case it is needed.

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
| Player loaded, and the list of transcripts is empty, or no transcript appears within 25 seconds and nothing shows that one exists | `no_transcript` |
| Player loaded and the player's list of transcripts (or its transcript request) shows one exists, but no transcript appears within 25 seconds | `error`, saying why (pane closed and no button found, or button clicked but nothing shown) and pointing to `spm probe` |
| Nothing conclusive before `--timeout` | `timeout` |

## Video download

`spm video` saves the recording's video as an MP4. It does not fetch a file; it plays the recording in the headless browser and keeps the frames the player produces.

**Why not a direct download.** The player streams the video as encrypted MPEG-DASH: a manifest from `…svc.ms/transform/videomanifest`, then AES-128-CBC segments from an `oneDrive.transcode` endpoint. There is no plain MP4 to GET. The item's `…/content` endpoint is the sanctioned download, and the owner can disable it; on the tested recording the signed-in viewer was denied it (the player's Download button read "You don't have permission"). The segment key endpoint (`VideoProtectionKey`) also refused a direct request (HTTP 401). So neither the finished file nor the key is simply fetchable.

**How it works instead.** DASH SEA encryption is not something the browser decrypts; the player's own JavaScript fetches the key and decrypts each segment, then hands the plaintext to the browser through Media Source Extensions. `spm video` captures at that point:

1. Before navigation, install a page script (`MediaCaptureScript`) that wraps `SourceBuffer.appendBuffer`. Every fragment the player appends — already decrypted — is copied aside, tagged with its track. The decryption key is never read.
2. Play the recording muted at high speed (default 16×). The default speed is set too, and the speed is put back whenever the player lowers it: loading a new source resets an element's speed to its default, which is otherwise 1×. When playback stalls, jump to the buffered frontier and resume, which keeps the engine fetching. Continue until the buffered range reaches the full duration, so every segment has been fetched and appended. Buffered ranges count only while the element plays media of the recording's length, and if the player's length grows the capture follows it.
3. Drain the captured fragments to one file per track, each a valid fragmented MP4 (`ftyp`+`moov`, then `moof`+`mdat`). The hook also records which media source each track belongs to.
4. Keep only the recording's tracks: from the newest media source that captured anything, the last audio and the last video track. Some players first load a lead-in — a few black, silent seconds — in a set of source buffers of its own; those tracks are dropped. `--verbose` lists every track and whether it was kept.
5. Join the kept tracks into one MP4 with **ffmpeg** (`-c copy`, no re-encode), and check that its length reaches the player's (within 2 seconds); otherwise fail rather than deliver a short file.

**Consequences.**
- It works whenever the recording can be watched, the view-only case included; it does not rely on download permission.
- The result is the rendition the player streams (for the tested recording, H.264 1920×1080 at 16 fps with AAC audio), not the original uploaded file.
- It takes roughly playback-time ÷ rate: a 30-minute recording in about two minutes.
- ffmpeg is an external dependency. It is found on `PATH`, at the `SPM_FFMPEG` path, or where winget installs it; if absent, the command fails fast with `dependency_missing` before the long capture.
- Completeness is checked against the player's own duration: capture ends only when the buffer reaches it. A recording whose length never settles ends in `timeout`.

Selectors and endpoints here depend on a page Microsoft may change; the capture hook needs only that the player uses Media Source Extensions, which is more stable than any selector.

### Part of a recording

`spm clip <address> --from --to` downloads only the requested part. The capture is the same, except that the player is moved to `--from` before it starts playing, and capture stops once the buffer reaches one second past `--to`. The player fetches the fragment that holds `--from`, which starts at the keyframe before it, so the captured tracks cover the range; they also hold the few seconds the player buffered on loading, before it was moved, and those are cut away. The joined capture keeps the recording's own timeline, so the range is then cut from it with the same times, exactly as `clip` cuts a local file (re-encoded by default, copied with `--copy`).

- The time taken is set by the length of the range, not of the recording: about the range ÷ 16, plus 20–30 seconds to start the browser and cut. A 5-minute range of the 68-minute mock took 52 seconds in all, against about 4½ minutes to download the whole recording.
- The result matches the same range cut from the full download: frames at the same times are identical (60 dB PSNR; one second off gives 20 dB) and the audio lines up (the difference is 34 dB below the signal).
- An end past the recording's end is clamped to it; a start past the end is a usage error.
- If nothing arrives from the start within a few seconds, the player is moved to the start again rather than nudged past it, so the first seconds are never skipped.
- The joined capture must reach the end of the range, and the clip must be as long as the range (within a second; with `--copy` it may be longer). Every cut, of a local file too, names its streams (`-map 0:v:0 -map 0:a:0?`) instead of letting ffmpeg choose, is written beside `--out` and moved into place only once its length is confirmed, and its measured length is reported (`durationMs`).
- For debugging, `SPM_KEEP_CAPTURE=1` keeps the temporary capture folder (the decrypted track files and the joined capture) and logs where it is. Delete it afterwards.

## Video segmentation

`spm segments` marks what a recording shows when, so that a person or an agent can go straight to a part: the slides that were shown, or the stretch where someone demonstrates something. Every moment gets one label:

| Label | Meaning |
| --- | --- |
| `PEOPLE` | Nothing is shared: participant video or avatars. |
| `SLIDES` | A presentation is shared. |
| `DEMO` | An application, browser or desktop is shared to show something, including pauses while the presenter talks. |

Inside slides segments, each distinct slide is listed with its time on screen, its builds (animation steps), whether it was shown before, and optionally a picture of it. With a transcript, every segment and slide carries the speakers and the text spoken while it was on screen. `spm clip` then cuts any time range out of the video, or downloads only that range from the recording's address.

The input is a local video, or a recording's address: then the video is downloaded as by `spm video` (to a temporary file, unless `--video` names one) and the transcript is fetched as by `spm transcript`. A recording without a transcript is segmented without text. If the transcript cannot be read (an error or a timeout, not just none), the video is segmented anyway: a warning goes to standard error and the JSON result carries `transcriptError`.

**Why from the pixels.** The player offers no record of who shared what when. Its item metadata has the recording's start and end and nothing else, and the table of contents is off for meeting recordings. The request named `cdnmedia/timelineeventstream` is not a list of events: it returns 16 bytes, the segment key, and is never used. Teams' own layout is regular enough to read instead.

### How it works

Everything runs on small greyscale frames: ffmpeg decodes 2 frames per second, scaled to 480×270. A 68-minute recording is analysed in about 40 seconds.

1. **Measure each frame** (`FeatureExtractor`) in the *stage*, the area left of the participant strip where Teams shows shared content or the gallery: how many pixels changed since the previous frame, a little or clearly, and the size of the box around them; the share of pixels on sharp edges; the share taken by the most common grey level; how much of the stage is letterboxed. Outside the stage: whether the top right corner is filled (a lone speaker fills the frame) and whether the strip under the presenter's video is black (one presenter sharing).
2. **People or shared content** (`SegmentClassifier`, stage 1). A camera picture changes in every frame and has few sharp edges; a shared screen is pixel-identical most of the time and full of edges. Each frame gets log-odds from those cues, and a two-state Viterbi pass picks the most likely sequence, with a cost for each switch, so a burst of scrolling does not become a people segment.
3. **Slides or demo** inside each share (stage 2). A demo shows frequent small changes: typing, the pointer, scrolling, menus. Slides stay still between jumps. Each frame is evidence one way or the other, and a second Viterbi pass with a high switching cost keeps a minute of idle demo as `DEMO`. Motion in every frame (a GIF or a video on a slide) counts as neither. A share under 10 seconds has too little activity to judge and is labelled by appearance. Because new content is often idle at first, each slides/demo boundary is then moved back to the visual jump that started it, preferring a jump where the letterbox changes (a different source).
4. **Slides** (`SlideDetector`). Each slides segment is decoded once more. A new state starts when more than 0.15 % of the stage differs from the current picture and the picture has settled; a moving pointer stays below that, an added line of text does not. Pixels that change in most frames (playing media) are ignored. States under a second are transitions. A short state that gives way to the picture before it, and changes only a compact area, is an overlay (a notification) and is dropped, as are black loading screens. A change that only adds ink to the slide's background is a *build* of the same slide; anything else is a new slide, or a slide shown again when the picture matches an earlier one, across the whole recording.
5. **Pictures.** With `--slides`, ffmpeg takes one full-resolution frame from the last state of each slide (so builds are complete), cropped to the non-black area: the slide without letterbox.

The constants were tuned on the mock recordings below; they are named in the code, next to the reasoning.

### Output

- **json.** `segments` (index, `type`, start and end in milliseconds and as `hh:mm:ss.fff`, the slides in it, speakers, text) and `slides` (index, `number`, segment, start, end, `buildStepsMs`, `revisit`, the slide's box in source pixels, `image`, speakers, text).
- **vtt.** One cue per segment, and one per slide inside slides segments: chapters for a player.
- **md.** For reading and for language models: a heading per segment, a sub-heading per slide with its picture and what was said.

```json
{
  "durationMs": 424900,
  "segments": [
    { "index": 2, "type": "SLIDES", "startMs": 82000, "endMs": 193000, "start": "00:01:22.000", "end": "00:03:13.000", "slides": [1, 2, 3, 4], "speakers": ["Presenter"], "text": "…" }
  ],
  "slides": [
    { "index": 1, "number": 1, "segment": 2, "startMs": 86000, "endMs": 102500, "buildStepsMs": [], "revisit": false, "box": { "x": 0, "y": 68, "width": 1672, "height": 944 }, "image": "C:\\…\\slide-001.png", "text": "…" }
  ]
}
```

### Ground truth and scoring

Ten mock recordings (Mocks 03–12) were made for this, each a genuine Teams recording with a `*.truth.json` file: the segments (labels as above, plus `UNKNOWN` for layout changes in progress), every slide change with its slide number and animation step, and events such as share start and stop, notifications and idle periods. Times are integer milliseconds from the first frame of the recording. The scenarios: mode switching, a demo with idle pauses, several participants and two presenters, slide edge cases, the three ways to share slides, short and noisy shares, demo variety, people only, no transcript, and a 68-minute recording.

`tools/SharePointMaster.SegmentationEval` runs the segmentation on a video and scores it against its truth file: label accuracy on a half-second grid (ignoring `UNKNOWN`), segment boundaries found within 3 seconds, slide changes found within 2.5 seconds, and whether each found change is correctly a build or a new slide. Results are in [Findings](#findings).

### Limits

- Tuned on Teams recordings at 1920×1080 and one Teams layout. Other meeting tools, gallery layouts or resolutions may need new constants.
- A participant without camera in a gallery of avatars is still, like a slide; a meeting of avatars only is likely to be read as slides.
- Slides that differ by one or two characters are not told apart (as fine as a moving pointer).
- The same deck shared as a window is not matched to the same deck shared full screen: the window frame changes the picture.
- PowerPoint Live is recorded as still images: builds appear complete at once, so they are not reported.
- Slide titles are not read; the transcript text is what makes slides searchable. Text recognition is a possible addition.

## Document conversion

`spm doc <url>` converts a Word document to Markdown. The test account typically may view the document but not download or print it, so the file itself is never fetched: the document is read from what Word for the web shows.

### How it works

1. **Open.** The address (the file's address or a sharing link) opens Word for the web in an editor frame (`WacFrame_Word_0`, `wordeditorframe.aspx`) in Viewing mode, or Editing mode for an account that may edit. An old `.doc` opens instead in the read-only viewer (`wordviewerframe.aspx`), which shows pages as pictures with no text; that is reported as an error. No access gives `access_denied`, as for recordings.
2. **Read the pages.** Word paints each paragraph on a canvas but keeps a hidden copy of the text in the page (`p.ParagraphTextContent`, or `p.Paragraph` for paragraphs with pictures and fields), made for screen readers. That copy carries the structure: `role="heading"` with `aria-level`, the paragraph style (`data-ccp-parastyle`: Title, Subtitle, heading N, Quote, caption, toc N, List Bullet …), list markers as text with the indent as padding, the formatting of each run (bold, italic, underline, strikethrough, superscript, subscript, the font), links as `<a href>`, tables as `<table>` with `colspan`, `rowspan` and `aria-rowindex`, pictures as SVG with the image embedded as data and the alt text in `<desc>`, equations as Office Math markup, note marks, comment highlights, and tracked insertions and deletions. Word fills in only the pages near the screen, and it lays a page out as empty paragraph shells (no runs, no paragraph mark) before it fills in the text, which on a heavy page can take seconds. So the reader scrolls the document in a tall window, and after each step waits until the pages on screen have no shells left and their text has stopped changing (at most five seconds). It keeps, for each page, the copy with the most text: a page leaving the screen is emptied gradually, and a half-emptied copy must not replace the complete one. At the end it goes back for any page it missed or that still looks unfilled, and checks the page count against Word's status bar ("Page N of M").
6. **Check.** The words read from the pages and notes are compared with Word's own count in the status bar ("N words"). Complete captures of the mock documents read 94 to 100% of it. Below 90%, or with a page still unfilled, the Markdown is written but the command warns, lists the pages, and exits with `incomplete` (9).
3. **Notes.** The note text is not on the page. Clicking a footnote mark opens a note panel that shows one note at a time ("1 / 4") with Previous and Next buttons; the reader opens it from the first mark and steps through with Next. Endnotes have their own sequence, read the same way.
4. **Comments.** The Comments button opens a pane of thread cards in document order, built only near view, so the reader scrolls it, expanding "N more replies". Each post gives its author, its time ("December 21, 2026 at 4:00 AM") and its HTML. A resolved thread is labelled "Resolved comment thread …".
5. **Convert.** `WordHtmlParser` (AngleSharp) turns the pages into a model of blocks (paragraphs with their kind, list marker and indent; tables; rules) and inline runs (styled text, links, line breaks, pictures, note references, comment ends). `MarkdownWriter` writes the Markdown and the image files. The capture can be saved (`--save-capture`) and converted again later without a browser.

Details that matter:

- **Page furniture.** Headers, footers and page numbers repeat on every page and are left out; the JSON result says when there were any (`headersAndFootersLeftOut`). A paragraph split by a page break appears on both pages with the same id; the parts are joined, and the second part can start with the last line of the first, which is dropped. A table split by a page break is joined: a table that ends a page and one that starts the next are one table (Word keeps a paragraph between two tables). A row split by the break has the same row index in both parts and is joined cell by cell, with the paragraphs and nested tables inside joined the same way. Word's repeated header row (`aria-hidden`) is dropped. The kept copies of two pages can come from slightly different layouts, so the top of one page can repeat the end of the one before: a paragraph whose id was already read with the same text, or a row whose index was already passed, is left out.
- **Layout tables.** Forms and templates are often built as a table that holds other tables, lists and whole sections of text, several levels deep. A Markdown table holds one line per cell and cannot nest, so a table is written as its contents when every row is a single full-width cell, or when a full-width row holds a nested table, a list, a heading or several paragraphs. The full-width rows become ordinary paragraphs, lists and tables, and each run of rows with several cells (the label and value rows of a form) becomes a table of its own. A small table inside an ordinary cell is written on one line per row, cells separated by " / ", and an empty one not at all. Columns empty in every row are dropped (Word's spans can add up to more columns than a table shows).
- **Lists in table cells** keep Word's markers ("1)", "a.") and show their levels by indenting with `&nbsp;`, since Markdown lists cannot be used in a cell.
- **Emphasis** that Word split at spell-check or revision boundaries is tidied: a space between two bold runs is bold (`**Go here**`, not `**Go** **here**`), and emphasis that stops inside a word covers the whole word.
- **Headings by size** (`--infer-headings`, off by default): a short paragraph on its own in the Normal style, in text at least 2 points larger than the body text and at least 16 points (or 14 points and bold), becomes a heading, with larger sizes at higher levels. Off by default because a large bold line is not always meant as a heading.
- **Links** through Microsoft Defender Safe Links (`*.safelinks.protection.outlook.com/?url=…`) are unwrapped to the address they protect. Links to bookmarks in the document are written as their text.
- **Formatting the style implies** (italic in a quote, a caption, a heading 4) is not repeated as emphasis.
- **Comment markers.** The highlight spans carry no thread id, so the n-th comment start in the document is the n-th thread in the pane (the pane lists threads in document order). The marker goes where the highlighted text ends; a resolved comment has no highlight, so its marker goes after the run where it starts. The "Pipe" classes only draw the bar in the margin.
- **Pictures** are saved as Word sent them: at the image's own resolution, except that very large images arrive scaled down (a 4000-pixel photo arrived 1600 pixels wide). A cropped or turned picture is rendered in the page as it appears, at that resolution, and saved as rendered. Charts, SmartArt, shapes and text boxes arrive as rendered PNG images.
- **Tracked changes** are shown accepted: deleted text is dropped, inserted text kept. Comments are kept, open and resolved.

### Output

A folder named after the document, which opens as it is in Obsidian (standard relative links, no wiki links), VS Code or GitHub:

```
Quarterly Plan/
  Quarterly Plan.md
  images/
    image-01.jpg
    image-02.png
```

The Markdown rules follow the mock document requirements: Title and Heading 1 as `#`, Subtitle in italics, `**bold**`, `*italic*`, `~~strike~~`, `<u>underline</u>`, `<sup>`/`<sub>`, monospace as code, consecutive monospace paragraphs as a fenced block, Quote as `>`, Shift+Enter as `<br>`, lists with the numbers Word shows (letters and roman numerals as numbers), GitHub pipe tables with merged cells left empty after the first, pictures as `![alt](images/image-NN.ext)`, footnotes as `[^1]` and endnotes as `[^i]`, a table of contents as a nested list without page numbers, equations as linear text, and comments as `[^cN]` footnotes under `## Comments` (`*(resolved)*` for resolved threads, replies indented). Characters that Markdown would read as markup are escaped.

### Limits

- The text inside text boxes and shapes is not in the page: they come out as their pictures only.
- Overlapping comments: where one comment starts inside another, the outer one is taken to end where Word next splits the text. Word splits text at comment boundaries, so this is usually right, but a formatting change inside the overlap is also a split.
- A line break inside a comment is not kept (the pane does not show it in its markup).
- Old `.doc` files are not supported (the read-only viewer has no text layer).
- Long documents take time: Word fills in pages only as they come into view, so every page is scrolled past (a 301-page document takes about two minutes).
- Colours, shading and font sizes are not kept, though in forms they can carry meaning (label and value cells, a highlighted question).
- Links to bookmarks lose their target; headers and footers are left out.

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

- `summary.json`: the outcome of sign-in, the hosts the navigation passed, how many elements each selector matches, the state of the list before and after one scroll step (rows in the DOM, their positions, the length of the list, scroll heights), and every request whose address mentions transcripts; also whether the pane was open on load, what opening it did (`AlreadyOpen`, `Clicked`, `ButtonNotFound`), every Transcript button candidate as found before any click (tag, role, label, toggle attributes, visible, inside the pane) and every other control whose label mentions transcripts,
- `side-rail.html`: the markup of the side rail around the Transcript button (or around a visible "Transcript" label, if no button was found), with tokens removed — enough to fix the button lookup without a headed session,
- `pane-before.html` and `pane-after-scroll.html`: the markup of the pane,
- `response-N.bin`: the bodies of those requests, where the browser still had them,
- `screenshot.png`.

The same summary is printed, as text or with `--json`.

No HAR file is written: it would hold the session cookies. Tokens in the saved markup are replaced, and addresses are recorded without their query. The output still contains meeting content, so its default directory is under `%LOCALAPPDATA%\SharePointMaster\probe`, outside the repository.

## Privacy and security

- Transcripts, videos and documents go only where the user directs them: standard output, or the named file or directory (the video defaults to `<title>.mp4`, a document to a `<name>` folder, in the current directory). `spm doc --save-capture` writes what the page showed, which contains the document.
- The profile directory holds session cookies. It is in the user's profile, protected by Windows file permissions, and removed by `auth logout`.
- No telemetry. The only network traffic is the browser talking to Microsoft's sign-in and the SharePoint site.
- Test fixtures are synthetic or sanitised. Real transcripts, videos, slide images, segmentation results, ground-truth files and probe captures are never committed.
- `spm segments` given an address keeps the downloaded video only where `--video` says; otherwise it is written to a temporary directory and deleted when the command ends. Slide images go only to the `--slides` directory. Analysis frames stay in memory.
- The utility retrieves what the session is shown — the transcript on the page, the video as it plays, the document as Word for the web displays it — and nothing the session is not shown. `spm doc` does not download the file, so it works where download and print are blocked, and reads only what the page renders. It does not break encryption or recover access it was refused: `spm video` keeps the frames the player itself decrypts for display, and never reads the decryption key. A recording the user cannot view yields `access_denied`.

## Testing

- **Unit tests:** reading of labels and times, removal of duplicates and ordering of scroll batches, the payload parser, the formatters and the classification of addresses, the choice of Transcript button and its open state, and the choice between `no_transcript` and an error when the pane never shows; for segmentation, the classifier on synthetic feature sequences, the slide detector on synthetic frames (builds, revisits, overlays, loading screens), the outputs and the clip arguments; for video, the choice of tracks (lead-in dropped), the capture range and the length checks; and, when ffmpeg is installed, cuts of small generated files (an end past the input, a start past it, a file with an extra black pair of streams). For documents, the parser and Markdown writer on hand-written markup in the shape Word renders (styles, runs, lists, merged and split tables, split paragraphs, pictures, notes, comment highlights, equations, dates). Run with `dotnet test`.
- **Manual acceptance:** `transcript` on each mock recording; compare the text with its control transcript (`*.control.vtt`). The 30-minute recording is the test that scrolling reaches the end.
- **Segmentation scoring:** `tools/SharePointMaster.SegmentationEval` against the ground truth of the mock recordings (see [Video segmentation](#video-segmentation)). Rerun it after any change to the classifier or the slide detector.
- **Document scoring:** `tools/SharePointMaster.DocumentEval` converts saved captures (`spm doc --save-capture`) and compares them with the expected Markdown and the `checks` of each mock document's truth file (see [Document conversion](#document-conversion)). Captures convert offline, so parser changes can be scored without a browser.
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

### 2026-12-25: mock recordings for segmentation

**Setup.** Ten new mock recordings (Mocks 03–12, 3 to 68 minutes), made to the scenarios listed under [Video segmentation](#video-segmentation), each with a ground-truth file, a control transcript, notes on what did not go to plan, and the decks used. Opened as a viewer that was given read access.

**Result.**
- At first only three of the ten opened: the share covered the folder with the truth files, not the folder where Teams saves recordings. The others showed "You don't have access" with a Request Access button. `spm` took that page for a slow player and ended in `timeout`; it now recognises it and ends in `access_denied`. Once the recordings were shared, all ten opened.
- The player's durations match the truth files to within 75 ms, so truth times can be used on the downloaded videos directly.
- All ten downloaded with `spm video`: 17 to 37 seconds each, 270 seconds for the 68-minute one.
- The truth files are consistent: ordered, contiguous segments covering the recording, valid labels, and every slide inside a slides segment.
- From the notes: Teams records PowerPoint Live as still images, so builds appear complete at once and animated pictures do not move; the slide edge cases were therefore shown as a full-screen slide show. PowerPoint Live shows a black "Loading…" screen for about 4 seconds when a share starts.

### 2026-12-25: the player has no share timeline

**Question.** Does the player expose when sharing started and stopped, or who presented?

**Result.** No. Over all ten recordings, the player's requests are the item, its analytics and reactions, thumbnails, the transcript list, the manifest and the segments. The item's `media` facet holds the recording's start and end times only, and its table of contents is off. `cdnmedia/timelineeventstream` returns 16 bytes with a key id: it is the segment key, not a timeline. A probe saved those responses by mistake; they were deleted at once, and `spm` never requests or reads that endpoint. Segmentation therefore works from the video.

### 2026-12-25: segmentation accuracy

**Setup.** `spm segments` on the ten mock videos, scored by `tools/SharePointMaster.SegmentationEval`. The rules were developed on Mocks 03–11; Mock 12 was held back until they were settled. It reuses their content, so it is a check of stability more than an independent test.

**Result.**

| Recording | Labels right | Boundaries found | Slide changes found | Found changes that are real |
| --- | --- | --- | --- | --- |
| 03 Mode switching | 100.0 % | 5 / 5 | 7 / 7 | 7 / 7 |
| 04 Demo heavy | 100.0 % | 2 / 2 | – | – |
| 05 Several participants | 100.0 % | 3 / 3 | 4 / 4 | 4 / 4 |
| 06 Slide edge cases | 99.9 % | 2 / 2 | 16 / 18 | 13 / 13 |
| 07 Sharing modes | 99.4 % | 10 / 10 | 12 / 12 | 12 / 12 |
| 08 Short and noisy | 98.0 % | 8 / 8 | 5 / 5 | 5 / 7 |
| 09 Demo variety | 100.0 % | 6 / 6 | – | – |
| 10 People only | 100.0 % | – | – | – |
| 11 No transcript | 100.0 % | 2 / 2 | 4 / 4 | 4 / 4 |
| 12 Long recording | 99.6 % | 62 / 62 | 84 / 88 | 78 / 84 |
| **All** | **99.7 %** | **100 / 100** | **132 / 138** | **123 / 131** |

- No boundary was invented: every boundary found is within 3 seconds of a true one; the mean offset is under a second.
- Every slide change found was correctly a build or a new slide (132 of 132).
- Mock 02, which has no truth file, gives one slides segment with 23 slides, at the times a separate scene-detection probe had found.
- Speed: 2–5 seconds for the short mocks, 40 seconds for 68 minutes, on top of the download.
- Misses: two slides that differ by one number (Mock 06, and its repeat in Mock 12); a 6-second demo shared and stopped at once, labelled slides (Mock 08); one notification held until the share stopped (Mock 08).

**Not covered.** Real meetings: real cameras throughout, galleries of avatars only, screens at other resolutions, other Teams layouts (Together mode, large gallery), other meeting tools, recordings not made in Teams.

### 2026-12-25: a recording without transcript

**Question.** (Open question 2.) How does a recording without transcript present itself?

**Setup.** Mock 11, recorded with transcription off. Transcription ran for a few seconds with the recording and stopped before anyone spoke.

**Result.** `spm transcript` ends in `no_transcript` (exit code 5) after about 29 seconds with every strategy: the 25-second wait for the pane, not an empty list. `spm segments` given the address continues without text.

### 2026-12-25: clipping by address, and an AAC encoder hang

**Question.** Can `spm clip` download only the requested part of a recording, and is the result the same as cutting the full download?

**Setup.** Mock 12 (68 minutes), range 40:00–45:00; Mock 11 (2:41), ranges at the very start, past the end, and with `--copy`.

**Result.**
- Moving the player to the start of the range before playing works: the player fetches from there, and the capture covers the range. The 5-minute range took 52 seconds; the whole recording takes about 4½ minutes.
- The clip matches the same range cut from the full download, frame for frame and with the audio in line (see [Part of a recording](#part-of-a-recording)). A full `spm video` download after the change is byte-identical to the one before.
- Cutting the first 20 seconds of Mock 11 never finished, from the address and from the local file alike: ffmpeg 9.1's AAC encoder, with its default coder (`twoloop`), stops advancing at 13.4 seconds of that recording's audio and spins. Decoding the audio is fine and it holds no invalid samples; the `fast` coder encodes it without trouble. `clip` now re-encodes audio with `-aac_coder fast`, and kills ffmpeg if the command is cancelled.

### 2026-12-25: a player lead-in made `clip` return 10 black seconds

**Question.** In another tenant, `spm clip` of a 34-minute recording (2 s to 2036.5 s) buffered the whole range and reported success, but wrote a 10-second clip, all black and silent. Why? (Investigated there by a separate agent; checked and fixed here.)

**Result.**
- The player there loads media twice: first a black, silent lead-in of about 12 seconds, then the recording. The capture hook recorded all four source buffers. `spm video` joined all four tracks, and the cut, naming no streams, let ffmpeg choose; it chose the lead-in pair (its own rules prefer, for example, the most audio channels). Cutting a 12-second lead-in from 2 seconds leaves 10. Neither ffmpeg (`-t` is a maximum) nor `clip` (which reported the range asked for) noticed. Reproduced here with generated files: without stream names, ffmpeg picks a 1080p black pair over the real one and writes exactly 10 seconds.
- A full `spm video` download there would have carried four streams, and `spm segments` could have analysed the lead-in, for the same reason.
- The capture there also ran at about real time instead of 16×, which matches the speed being reset to its default when the player loaded the recording after the lead-in.

**Fix.** Keep only the recording's tracks; name the streams in every ffmpeg call; keep the speed; check the lengths of the joined capture and of the clip, and report the measured length (see [Video download](#video-download) and [Part of a recording](#part-of-a-recording)). On the mock recordings, which have no lead-in, the results are unchanged: a full download is byte-identical, clips match as before, and the segmentation scores are the same.

**Unverified.** The fix has not yet been run in the tenant with the lead-in. If the player there reported the lead-in's length before the recording's, the capture follows the longer length once it appears, but a whole download could still stop early if the recording's length never appears during capture.

### 2026-12-28: a transcript pane closed on load gave `no_transcript`

**Question.** In another tenant, `spm transcript` ended in `no_transcript` for a recording that has a transcript the user can read, with every strategy. Why? (Investigated there by a separate agent; checked and fixed here.)

**Result.**
- There the transcript pane opens closed. The player then fetches only the list of transcripts (one), not the document, so the network capture had nothing either. `spm probe` there found the Transcript button visible in the side rail, but the selector `button[role='menuitem'][aria-label='Transcript']` matched nothing, and the extractor gave up silently on every try.
- Here, the same selector matches the button with the pane open and closed alike (`aria-expanded` switches), so the markup differs between the tenants' players, and may change in any tenant.
- Here, a closed pane stays in the page, hidden, rows included: the "pane present means open" check the investigation proposed would have treated it as open, and the old readiness check would have tried to read a hidden list.
- The error was wrong as well: the player had listed one transcript, yet the command answered `no_transcript`, which tells a caller not to retry.

**Fix.** Find the button by role and exact name; treat the pane as open only when visible; report an error, not `no_transcript`, when the player shows a transcript exists; have `spm probe` record the button candidates and the side rail; let `spm segments` go on without a transcript that cannot be read (see [Opening the pane](#opening-the-pane)). A direct request for the transcript document, bypassing the pane, was considered and left out: the utility takes what the player fetches.

**Unverified.** Whether the lookup by role and name finds the button in the tenant with the failure. If not, `spm probe` there now records what it needs to fix it (`transcriptButtons`, `transcriptLabels`, `side-rail.html`), and the command fails with a message that says so.

### 2026-12-31: Word documents, against fifteen mock documents

**Question.** Can a Word document the account may only view be converted to Markdown from what Word for the web shows, with its formatting, pictures, notes and comments? (Fifteen mock documents, each with the expected Markdown, its pictures and a truth file of checks: text formatting, lists, tables, pictures and objects, notes, comments and tracked changes, four access variants, unusual characters, a 301-page document, an empty document and an old `.doc`.)

**Result.** Every document opened headless in Viewing mode, except the one the account may edit, which opened in Editing mode with the same markup. Scored with `SharePointMaster.DocumentEval` against the expected Markdown: 2860 of 2865 lines and 199 of 202 checks. Ten documents match line for line, and the 301-page document is read in about two minutes. The account without access gets `access_denied`, and the `.doc` gets an error naming the read-only viewer. The five lines that differ:
- 3 lines: the text inside a text box and two shapes. It is not in the page, only in their pictures.
- 1 line: a line break inside a comment. The pane's markup has none.
- 1 line: an expected file kept a non-breaking space that the requirements say becomes a normal space.

What it took:
- **Comment highlights.** Word marks commented text only once it has loaded the comments. Pages read before that show open comments without highlight, like resolved ones, so the markers were put in the wrong places. Opening the pane before reading the pages loads them. The threads are still read last, because a pane opened straight after load can list only some of them (6 of 10 in one run).
- **Two paragraph forms.** Word renders a paragraph either as canvas text (`p.ParagraphTextContent`) or as HTML (`p.Paragraph`, inside `.OutlineElement`), and which form a paragraph gets varies from run to run. In the HTML form, part of a list item's indent is on its wrapper `div`.
- **Page breaks.** A paragraph split by a page break can have an empty paragraph after its first part, and its second part can repeat the first part's last line or picture. A table row split by a page break comes back with the same row index.
- **Pages leaving the screen.** Word empties a page gradually as it scrolls away, so a page is kept only from a snapshot taken while it is on screen.
- **Turned pictures.** The SVG frame of a turned picture is larger than the picture. The picture is rendered to its clip path.
- **Very large pictures** arrive scaled down: a 4000-pixel photo came as 1600 pixels. Charts, SmartArt and shapes arrive as Word's own renders, at about half the resolution of the expected pictures.

**Unverified.** Real documents with sections, columns, content controls, or more comments than the pane shows at once (it is scrolled, but only ten threads have been read). Only the mock documents have been read.
### 2026-12-31: a complex form in another tenant lost most of its text

**Question.** In another tenant, `spm doc` on a 16-page landscape form lost most of its text without reporting it, and turned its tables into junk. The form was built as a layout table holding tables four levels deep. Why? (Investigated there by a separate agent, from structure only, with no document text; checked and fixed here.)

**Result.**
- **Text missing, silently.** On pages 1–13 Word had laid out the paragraphs as empty shells and not yet filled them in when the reader moved on after its fixed 600 ms. Only the last screen, where the reader waits at the end, was complete. Two runs read 2,175 and 1,146 of Word's 5,125 words, and neither said so. A later, emptier copy of a page could also replace a fuller one.
- **Junk tables.** The layout table's first row ran over eight pages. Each part starts again at row index 1, and a part was joined only when it started at a higher row index, so it became eight one-row tables. Their nested tables printed as ` / ` separators around empty cells.
- **Nested content lost.** Nested tables were squeezed into one cell line each, and the forms four levels down went with them.
- **Smaller faults.** Form B came out 9 columns wide, because Word's spans add up to more columns than the table shows. Lists in cells lost their levels and were renumbered. Bold was split as `**Go** **here**` and `**strateg**y`. Large Normal-style titles stayed plain text.

**Fix.** Wait for the pages on screen to fill, keep the fullest copy of each page, go back to pages still unfilled, and compare the words with Word's count: an incomplete capture now warns and exits with `incomplete` (9). Join tables across page breaks when one ends a page and the next starts the following page, including a row split in two and the tables inside it. Write layout tables as their contents, drop empty columns, keep list markers and levels in cells, tidy split emphasis, unwrap Safe Links, and infer headings from size on request (`--infer-headings`). See [Document conversion](#document-conversion). The mock documents score as before.

**Replica.** The source document is protected by a sensitivity label, so it cannot be read here. A content-free replica was built from the investigation's description instead: a layout table holding a chooser, Form A four levels deep with a metrics table, a two-level `1)`/`a.` list, Form B on an irregular six-column grid, reference tables with merged headers, 20 links and 2 bookmarks, over 11 landscape pages. Read three times in Word for the web, all 295 paragraphs came out in document order (checked against the list desktop Word gives), with identical Markdown each time. Each run took about 25 seconds and read 98 to 101% of Word's word count. Other results:
- 18 external links, with the Safe Links one unwrapped; the 2 bookmark links as text.
- Form A's label rows and Form B's as two-column tables.
- The metrics table as a table of its own.
- The `1)`/`a.` list nested.

The three runs first differed: one repeated two paragraphs of a table row split across pages. The kept copies of two pages had come from slightly different layouts, so the top of one page repeated the end of the one before. Paragraphs are now identified by Word's paragraph id and rows by their index, and a paragraph or row already read is left out.

**Unverified.** Whether the wait is enough in the other tenant; the completeness check will say if it is not.

## Implementation status

| Part | State |
| --- | --- |
| CLI, exit codes, output rules | Done. |
| Silent sign-in, `auth status` | Done. |
| Stored session: `auth login`, `auth logout` | Done; sign-in by a person untested. |
| `probe` | Done; records the Transcript button and side rail, and tries to open a closed pane. |
| Pane extraction | Done. |
| Network capture fallback | Done; tested by forcing it with `--strategy network`. |
| Formats `json`, `vtt`, `md` | Done. |
| Video download (`video`) | Done; twelve recordings, two tracks each. Needs ffmpeg. |
| Segmentation (`segments`) | Done; scored on ten mock recordings. Needs ffmpeg. |
| Clips (`clip`) | Done, from a local file or from an address (only the range is downloaded). Needs ffmpeg. |
| Word documents (`doc`) | Done; scored on fifteen mock documents. Old `.doc` files (read-only viewer) are not supported. |

## Open questions

1. Does silent sign-in hold in other environments? In the cases tested so far (two machines), headless sign-in worked.
2. Does `spm video` hold up when the player offers a quality ladder and switches rendition mid-playback, or when there is no audio track? Only single-quality, two-track recordings have been captured. Capturing at a fixed low speed should discourage switching, but this is untested.
3. How well does segmentation carry over to real meetings: real cameras, galleries of avatars, other Teams layouts and screen resolutions? The constants were tuned on mock recordings only.
4. Should slide titles be read with text recognition (for example the OCR built into Windows), so that slides can be found by what they say and not only by what was said?

Answered on 2026-12-25: a recording without transcript ends in `no_transcript` after the 25-second wait; see [Findings](#findings).

Decided on 2026-12-25:

- The executable keeps the name `spm`.
- Packaging stays the publish folder. A single file is not pursued for now.
