# sharepoint-master

A command line utility for Windows that lets people and AI agents retrieve content from Microsoft SharePoint by automating Microsoft Edge: the transcript of a meeting recording, the recording's video, a map of what the video shows when — people, slides or a demo, with a picture of every slide — and the content of a Word document as Markdown, with its pictures, notes and comments.

Design, findings and open questions: [documentation/Design.md](documentation/Design.md).

## Requirements

- Windows 10 or 11 with Microsoft Edge.
- .NET 10 SDK to build; .NET 10 runtime to run.
- A machine signed in to the organisation (joined to Entra ID), so that Edge signs in by itself. Otherwise, run `spm auth login` once.
- For `spm video`, `spm segments` and `spm clip`: ffmpeg on `PATH` (for example `winget install Gyan.FFmpeg`), or the `SPM_FFMPEG` environment variable pointing at `ffmpeg.exe`.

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
spm video "<address>"                                       download the video as <title>.mp4
spm video "<address>" --out meeting.mp4                     download the video to a named file
spm segments "<address>" --slides slides --out map.md       what is shown when, with slide pictures and what was said
spm segments meeting.mp4 --transcript t.json --json         the same for a downloaded video, as JSON
spm clip meeting.mp4 --from 3:13 --to 4:38 --out demo.mp4   cut out one part, for example a demo segment
spm clip "<address>" --from 40:00 --to 45:00 --out part.mp4 download only that part of the recording
spm doc "<address of a Word document>"                      Markdown and pictures in a folder named after the document
spm doc "<address>" --out C:\Vault\Notes --no-comments      into an Obsidian vault, without the comments
spm auth status --url "<address>"                           does sign-in work?
spm --help
```

The address is the one in the browser when the recording plays (`…/_layouts/15/stream.aspx?id=…`), or for `spm doc` the address of the document or a sharing link to it. Quote it.

`spm video` plays the recording in the headless browser and captures the frames the player decrypts, so it takes a little while — a 30-minute recording is captured in about two minutes. The result is the rendition the player streams, not the original uploaded file. It works whenever you can watch the recording, including when the player does not let you download it.

`spm segments` labels every moment of a recording `PEOPLE`, `SLIDES` or `DEMO`, lists each slide with its time on screen and builds, and with `--slides` saves a picture of each slide, cropped to the slide. Given an address, it downloads the video (kept only with `--video <file>`) and the transcript first, and attaches to each segment and slide what was said while it was on screen. Output is Markdown, JSON, or WebVTT chapters (`--format vtt`). It reads the video itself, so it needs no download permission either; how it works and how accurate it is on the mock recordings is in the design document.

`spm clip` given an address plays and captures only the requested part, so its time depends on the length of the part, not of the recording: five minutes out of an hour takes under a minute. By default the clip is re-encoded so it starts and ends exactly where asked; `--copy` is faster but starts at the keyframe before `--from`.

`spm doc` opens the document in Word for the web, scrolls through every page and reads what Word shows, so it works with view-only access, when download and print are blocked. It writes `<name>/<name>.md` and the pictures in `<name>/images/`, linked with ordinary relative links, so the folder opens as it is in Obsidian, VS Code or GitHub. Headings, lists, tables, links, text formatting, footnotes and endnotes are kept; equations become linear text (`a^2+b^2=c^2`). Comments, open and resolved, become footnotes (`[^c1]`) listed under "Comments" at the end. Pending tracked changes are shown accepted: the result is the final text. A cropped or turned picture is saved as it appears on the page. Forms built from tables inside tables are written as their contents: the text, lists and inner tables in order, with label and value rows as small tables. `--infer-headings` turns titles made of large text, rather than a heading style, into headings. Old `.doc` files, which open in Word's read-only viewer, are not supported. A long document takes a while: a 300-page document is read in about two minutes.

`spm doc` checks that it read the whole document: it compares the words it read with Word's own count. If text is missing, it still writes the Markdown but says so, lists the pages, and exits with `incomplete` (9); the JSON result has `complete`, `expectedWords`, `capturedWords`, `incompletePages` and `warnings`.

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
| 4 | `access_denied` | The recording or document does not exist, or the user may not view it. |
| 5 | `no_transcript` | The recording has no transcript. |
| 6 | `timeout` | The page or the transcript did not load in time. |
| 7 | `busy` | Another `spm` process holds the stored browser profile. |
| 8 | `dependency_missing` | A needed external tool is absent. `video`, `segments` and `clip` need ffmpeg. |
| 9 | `incomplete` | `doc` wrote the Markdown, but not all of the document could be read. Retrying can help. |

## Data on the machine

Everything the utility keeps is under `%LOCALAPPDATA%\SharePointMaster`: the stored session after `auth login`, and the captures of `spm probe`. Transcripts, videos, segment maps, slide pictures and documents go only where you direct them. `spm doc --save-capture` writes what the page showed, for diagnosis; it contains the document. The temporary capture of `video`, `segments` and `clip` is deleted after each run, unless `SPM_KEEP_CAPTURE=1` is set for debugging.
