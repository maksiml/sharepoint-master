namespace SharePointMaster.Core.Media;

/// <summary>
/// The page script that captures the video as it plays. The Stream player streams the
/// recording as encrypted fragments and decrypts them in JavaScript before handing the
/// plaintext to the browser's media engine through Media Source Extensions. This hook sits
/// on <c>SourceBuffer.appendBuffer</c> and keeps a copy of those already-decrypted fragments,
/// the same bytes the player feeds the decoder. It never reads the decryption key.
///
/// It must be installed before the page's own scripts run (see <see cref="VideoDownloader"/>),
/// so that it is in place when the player creates its source buffers.
/// </summary>
public static class MediaCaptureScript
{
    /// <summary>
    /// Records, per source buffer, the fragments the player appends. Fragments wait on
    /// <c>window.__spmCap.q</c> as <c>{ i, b }</c> (track index, base64) until the host drains them.
    /// <c>window.__spmCap.tracks</c> holds, per track index, its MIME type and the order of the
    /// media source it belongs to: some players load a lead-in (a few black, silent seconds) in
    /// one set of source buffers before the recording in another.
    /// </summary>
    public const string Hook = """
        (() => {
          const cap = window.__spmCap = { q: [], mimes: [], tracks: [] };
          const b64 = (buf) => {
            const u = new Uint8Array(buf); let s = ''; const chunk = 0x8000;
            for (let i = 0; i < u.length; i += chunk) s += String.fromCharCode.apply(null, u.subarray(i, i + chunk));
            return btoa(s);
          };
          if (!window.MediaSource) { cap.unsupported = true; return; }
          const sources = new WeakMap();
          let nextSource = 0;
          const addSourceBuffer = MediaSource.prototype.addSourceBuffer;
          MediaSource.prototype.addSourceBuffer = function (mime) {
            if (!sources.has(this)) sources.set(this, nextSource++);
            const sb = addSourceBuffer.call(this, mime);
            const index = cap.mimes.length;
            cap.mimes.push(mime);
            cap.tracks.push({ mime, source: sources.get(this) });
            const append = sb.appendBuffer;
            sb.appendBuffer = function (data) {
              try {
                const ab = data.buffer ? data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) : data;
                cap.q.push({ i: index, b: b64(ab) });
              } catch (e) { /* capture must never break playback */ }
              return append.call(this, data);
            };
            return sb;
          };
        })();
        """;

    /// <summary>Takes the queued fragments and empties the queue. Returns a JSON array of <c>{ i, b }</c>.</summary>
    public const string Drain = "() => { const q = window.__spmCap.q; window.__spmCap.q = []; return JSON.stringify(q); }";

    /// <summary>
    /// Reports playback state: current time, the buffered ranges as <c>[start, end]</c> pairs, and
    /// whether paused.
    /// </summary>
    public const string State = """
        () => {
          const v = document.querySelector('video');
          if (!v) return JSON.stringify({ missing: true });
          const ranges = [];
          for (let i = 0; i < v.buffered.length; i++) ranges.push([v.buffered.start(i), v.buffered.end(i)]);
          return JSON.stringify({
            time: v.currentTime,
            duration: v.duration,
            rate: v.playbackRate,
            ranges,
            paused: v.paused,
            unsupported: !!window.__spmCap.unsupported,
          });
        }
        """;

    /// <summary>
    /// Mutes the player, moves it to <c>start</c> seconds (when above zero), and starts it playing
    /// at <c>rate</c>. The default rate is set too: loading a new source (as when the player moves
    /// from a lead-in to the recording) resets the rate to the default, which is otherwise 1.
    /// </summary>
    public const string Play = """
        ({ rate, start }) => {
          const v = document.querySelector('video');
          if (!v) return;
          v.muted = true;
          if (start > 0) v.currentTime = start;
          v.defaultPlaybackRate = rate;
          v.playbackRate = rate;
          const p = v.play();
          if (p && p.catch) p.catch(() => {});
        }
        """;

    /// <summary>Puts the playback rate (and the default rate) back to <c>rate</c>.</summary>
    public const string SetRate = """
        (rate) => {
          const v = document.querySelector('video');
          if (!v) return;
          v.defaultPlaybackRate = rate;
          v.playbackRate = rate;
        }
        """;

    /// <summary>
    /// Keeps playback moving when it stalls: jumps to the buffered frontier if there is buffered
    /// content ahead, otherwise nudges forward a little, then resumes play at <c>rate</c>. Riding
    /// the frontier makes the engine keep fetching, so every fragment is appended.
    /// </summary>
    public const string Advance = """
        ({ end, rate }) => {
          const v = document.querySelector('video');
          if (!v) return;
          if (end > v.currentTime + 1) v.currentTime = end - 0.1;
          else v.currentTime = v.currentTime + 2;
          v.defaultPlaybackRate = rate;
          v.playbackRate = rate;
          const p = v.play();
          if (p && p.catch) p.catch(() => {});
        }
        """;
}
