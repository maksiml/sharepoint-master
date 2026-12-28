using System.Text.RegularExpressions;

namespace SharePointMaster.Core.Extraction;

/// <summary>
/// Everything that depends on the markup of the Stream player. Microsoft may change that markup;
/// this is the one place to fix it. Recorded from the live page on 2026-12-24.
/// </summary>
public static class PaneSelectors
{
    /// <summary>The video element; its presence means the player has loaded.</summary>
    public const string Video = "video";

    /// <summary>The transcript pane.</summary>
    public const string Pane = "#OneTranscript";

    /// <summary>The scrolling element that holds the virtualised list of entries.</summary>
    public const string ScrollContainer =
        "#scrollToTargetTargetedFocusZone, [data-testid='scroll-to-target-targeted-focus-zone']";

    /// <summary>One row of the list: a spoken entry or a meeting event. Carries its position in the list.</summary>
    public const string Row = "[role='listitem'][aria-posinset]";

    /// <summary>A row that is speech. Meeting events ("started transcription") do not match.</summary>
    public const string SpeechText = "[data-transcript-copy-field='text']";

    /// <summary>The cell around a row; holds the speaker header where a speaker group starts.</summary>
    public const string ListItem = "[id^='listItem-']";

    public const string Speaker = "[data-transcript-copy-field='speaker']";

    public const string Timestamp = "[data-transcript-copy-field='timestamp']";

    /// <summary>Group around one entry; its aria-label reads "Speaker 0 minutes 23 seconds".</summary>
    public const string EntryGroup = "[role='group']";

    /// <summary>
    /// The accessible name of the side-rail button that opens and closes the pane. It is found by
    /// role and this exact name (see <see cref="PaneOpener"/>), not by one CSS selector: in the
    /// recorded tenant it is <c>button[role='menuitem'][aria-label='Transcript']</c> with
    /// <c>aria-expanded</c>, in both states, but in another tenant that selector matched nothing.
    /// The exact name leaves out "Close Transcript" and the pane's own "Transcript" heading.
    /// </summary>
    public const string TranscriptButtonName = "Transcript";

    /// <summary>
    /// Text of the pages SharePoint shows instead of the player: "This item might not exist or is
    /// no longer available" (deleted, or hidden from the user) and "You don't have access" with a
    /// Request Access button (the item exists but is not shared with the user). English only; in
    /// other languages the command ends in a timeout.
    /// </summary>
    public static readonly Regex UnavailableText = new(
        @"This item might not exist or is no longer available|You don['’]t have access",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>The selectors as an argument for the scripts below.</summary>
    public static object AsArgument() => new
    {
        scroll = ScrollContainer,
        row = Row,
        text = SpeechText,
        listItem = ListItem,
        speaker = Speaker,
        timestamp = Timestamp,
        group = EntryGroup,
    };

    /// <summary>Returns the rows now in the DOM and the scroll state, as JSON, or null without a list.</summary>
    public const string SnapshotScript = """
        (s) => {
          const sc = document.querySelector(s.scroll);
          if (!sc) return null;
          const num = (v) => { const n = parseInt(v, 10); return Number.isNaN(n) ? null : n; };
          const rows = [];
          for (const el of sc.querySelectorAll(s.row)) {
            const item = el.closest(s.listItem);
            const group = el.closest(s.group);
            const speaker = item ? item.querySelector(s.speaker) : null;
            const time = item ? item.querySelector(s.timestamp) : null;
            rows.push({
              id: el.getAttribute('data-transcript-entry-id'),
              position: num(el.getAttribute('aria-posinset')),
              setSize: num(el.getAttribute('aria-setsize')),
              isSpeech: el.matches(s.text),
              text: el.textContent,
              label: group ? group.getAttribute('aria-label') : null,
              speaker: speaker ? speaker.textContent : null,
              time: time ? time.textContent : null,
            });
          }
          return JSON.stringify({
            rows,
            scrollTop: sc.scrollTop,
            clientHeight: sc.clientHeight,
            scrollHeight: sc.scrollHeight,
          });
        }
        """;

    /// <summary>Scrolls the list to an absolute offset; a negative offset means one step down.</summary>
    public const string ScrollScript = """
        (a) => {
          const sc = document.querySelector(a.scroll);
          if (!sc) return;
          sc.scrollTop = a.top < 0 ? sc.scrollTop + Math.floor(sc.clientHeight * 0.8) : a.top;
        }
        """;
}
