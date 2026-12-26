# sharepoint-master

A command line utility for Windows that lets people and AI agents retrieve content from Microsoft SharePoint by automating Microsoft Edge: the transcript of a meeting recording, the recording's video, and a map of what the video shows when — people, slides or a demo, with a picture of every slide.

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
spm auth status --url "<address>"                           does sign-in work?
spm --help
```

The address is the one in the browser when the recording plays (`…/_layouts/15/stream.aspx?id=…`). Quote it.

`spm video` plays the recording in the headless browser and captures the frames the player decrypts, so it takes a little while — a 30-minute recording is captured in about two minutes. The result is the rendition the player streams, not the original uploaded file. It works whenever you can watch the recording, including when the player does not let you download it.

`spm segments` labels every moment of a recording `PEOPLE`, `SLIDES` or `DEMO`, lists each slide with its time on screen and builds, and with `--slides` saves a picture of each slide, cropped to the slide. Given an address, it downloads the video (kept only with `--video <file>`) and the transcript first, and attaches to each segment and slide what was said while it was on screen. Output is Markdown, JSON, or WebVTT chapters (`--format vtt`). It reads the video itself, so it needs no download permission either; how it works and how accurate it is on the mock recordings is in the design document.

`spm clip` given an address plays and captures only the requested part, so its time depends on the length of the part, not of the recording: five minutes out of an hour takes under a minute. By default the clip is re-encoded so it starts and ends exactly where asked; `--copy` is faster but starts at the keyframe before `--from`.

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
| 8 | `dependency_missing` | A needed external tool is absent. `video`, `segments` and `clip` need ffmpeg. |

## Data on the machine

Everything the utility keeps is under `%LOCALAPPDATA%\SharePointMaster`: the stored session after `auth login`, and the captures of `spm probe`. Transcripts, videos, segment maps and slide pictures go only where you direct them. The temporary capture of `video`, `segments` and `clip` is deleted after each run, unless `SPM_KEEP_CAPTURE=1` is set for debugging.
