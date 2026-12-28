using System.Text.Json;
using Microsoft.Playwright;

namespace SharePointMaster.Core.Extraction;

/// <summary>What one element that could be the Transcript button looks like.</summary>
public sealed record ButtonState(
    string Tag,
    string? Role,
    string? Label,
    string? Text,
    string? Expanded,
    string? Pressed,
    string? Selected,
    string? Checked,
    bool InPane,
    bool Visible);

public enum PaneOpenResult
{
    /// <summary>The pane is visible, or the button says it is open. Nothing was clicked.</summary>
    AlreadyOpen,

    /// <summary>The pane was closed and the button was clicked.</summary>
    Clicked,

    /// <summary>The pane is closed and no Transcript button was found.</summary>
    ButtonNotFound,
}

public sealed record PaneOpenAttempt(PaneOpenResult Result, ButtonState? Button);

/// <summary>
/// Finds the Transcript button of the player's side rail and opens the transcript pane with it.
/// The pane may be closed when the page loads; then the player does not even fetch the transcript.
/// </summary>
public static class PaneOpener
{
    /// <summary>Roles the button has been seen with or may plausibly have, most likely first.</summary>
    private static readonly AriaRole[] Roles =
    [
        AriaRole.Menuitem, AriaRole.Button, AriaRole.Tab, AriaRole.Menuitemcheckbox,
        AriaRole.Menuitemradio, AriaRole.Switch, AriaRole.Checkbox,
    ];

    private const string DescribeScript = """
        (el, pane) => {
          const r = el.getBoundingClientRect();
          const style = getComputedStyle(el);
          const own = [...el.childNodes].filter(n => n.nodeType === 3).map(n => n.textContent).join('').trim();
          return JSON.stringify({
            tag: el.tagName.toLowerCase(),
            role: el.getAttribute('role'),
            label: el.getAttribute('aria-label'),
            text: (own || el.textContent || '').trim().slice(0, 60) || null,
            expanded: el.getAttribute('aria-expanded'),
            pressed: el.getAttribute('aria-pressed'),
            selected: el.getAttribute('aria-selected'),
            checked: el.getAttribute('aria-checked'),
            inPane: !!el.closest(pane),
            visible: r.width > 0 && r.height > 0 && style.visibility !== 'hidden' && style.display !== 'none',
          });
        }
        """;

    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);

    /// <summary>
    /// Every element named exactly "Transcript" with one of the button roles, in the order tried,
    /// with what it looks like. The chosen one is the first that <see cref="Pick"/> accepts.
    /// </summary>
    public static async Task<IReadOnlyList<(ILocator Element, ButtonState State)>> FindAsync(IPage page)
    {
        var found = new List<(ILocator, ButtonState)>();
        foreach (var role in Roles)
        {
            var matches = page.GetByRole(role, new() { Name = PaneSelectors.TranscriptButtonName, Exact = true });
            var count = await matches.CountAsync();
            for (var i = 0; i < count && found.Count < 20; i++)
            {
                var element = matches.Nth(i);
                var json = await element.EvaluateAsync<string>(DescribeScript, PaneSelectors.Pane);
                found.Add((element, JsonSerializer.Deserialize<ButtonState>(json, Json)!));
            }
        }

        return found;
    }

    /// <summary>The index of the button to use: the first visible one outside the pane, or -1.</summary>
    public static int Pick(IReadOnlyList<ButtonState> candidates)
    {
        for (var i = 0; i < candidates.Count; i++)
        {
            if (candidates[i].Visible && !candidates[i].InPane) return i;
        }

        return -1;
    }

    /// <summary>Whether the button itself says the pane is open, by any of the usual toggle states.</summary>
    public static bool SaysOpen(ButtonState button) =>
        new[] { button.Expanded, button.Pressed, button.Selected, button.Checked }
            .Any(v => string.Equals(v, "true", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Whether the transcript pane is visible. A closed pane may stay in the page, hidden, so being
    /// present is not enough.
    /// </summary>
    public static async Task<bool> PaneVisibleAsync(IPage page) =>
        await page.Locator(PaneSelectors.Pane).First.IsVisibleAsync()
        || await page.Locator(PaneSelectors.ScrollContainer).First.IsVisibleAsync();

    /// <summary>Opens the pane if it is closed: clicks the Transcript button at most once.</summary>
    public static async Task<PaneOpenAttempt> TryOpenAsync(IPage page)
    {
        var candidates = await FindAsync(page);
        var index = Pick(candidates.Select(c => c.State).ToList());
        var button = index < 0 ? null : candidates[index].State;

        if (await PaneVisibleAsync(page)) return new PaneOpenAttempt(PaneOpenResult.AlreadyOpen, button);
        if (button is null) return new PaneOpenAttempt(PaneOpenResult.ButtonNotFound, null);
        if (SaysOpen(button)) return new PaneOpenAttempt(PaneOpenResult.AlreadyOpen, button);

        await candidates[index].Element.ClickAsync(new() { Timeout = 3000 });
        return new PaneOpenAttempt(PaneOpenResult.Clicked, button);
    }
}
