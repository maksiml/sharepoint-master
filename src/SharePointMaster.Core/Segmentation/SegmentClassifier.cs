namespace SharePointMaster.Core.Segmentation;

public enum SegmentType
{
    People,
    Slides,
    Demo,
}

/// <summary>
/// Labels every analysis frame PEOPLE, SLIDES or DEMO, in two stages:
/// <list type="number">
/// <item>People or shared content. Camera pictures change in every frame and have few sharp
/// edges; shared screens stay pixel-identical most of the time and are full of edges. A lone
/// speaker fills the frame; a presenter's video sits in a strip with black below it.</item>
/// <item>Inside each share, slides or demo. A demo shows frequent small changes (typing,
/// pointer, scrolling); slides stay still between jumps. A demo that pauses keeps its label,
/// because switching label costs more than a pause of a minute.</item>
/// </list>
/// Each stage picks the most likely label sequence with the Viterbi algorithm. The constants
/// were tuned on the mock recordings and their ground truth (see documentation/Design.md).
/// </summary>
public static class SegmentClassifier
{
    private const double Fps = FrameReader.Fps;

    // Stage 1
    private const double MovingDiffLow = 0.004;
    private const double PeopleSwitchCost = 6.0;
    private const double EdgeSlope = 60.0;

    // Stage 2
    private const double PSmallDemo = 0.30;
    private const double PSmallSlides = 0.06;
    private const double TypeSwitchCost = 30.0;
    private const double BigChange = 0.05;
    private static readonly int SnapBackFrames = (int)(40 * Fps);
    private static readonly int ShortShareFrames = (int)(10 * Fps);

    public static SegmentType[] Classify(IReadOnlyList<FrameFeatures> frames)
    {
        var n = frames.Count;
        var labels = new SegmentType[n];
        if (n == 0) return labels;

        var people = Viterbi(PeopleEvidence(frames), _ => PeopleSwitchCost);
        var i = 0;
        while (i < n)
        {
            if (people[i]) { labels[i] = SegmentType.People; i++; continue; }

            var j = i;
            while (j < n && !people[j]) j++;
            var share = new FrameFeatures[j - i];
            for (var k = 0; k < share.Length; k++) share[k] = frames[i + k];

            var evidence = DemoEvidence(share);
            bool[] demo;
            if (share.Length < ShortShareFrames)
            {
                // Too short to show activity: decide by appearance alone.
                var isDemo = evidence.Sum() > 0;
                demo = Enumerable.Repeat(isDemo, share.Length).ToArray();
            }
            else
            {
                demo = Snap(share, Viterbi(evidence, _ => TypeSwitchCost));
            }

            for (var k = 0; k < share.Length; k++) labels[i + k] = demo[k] ? SegmentType.Demo : SegmentType.Slides;
            i = j;
        }

        return labels;
    }

    /// <summary>Log-odds per frame that it shows people rather than shared content.</summary>
    internal static double[] PeopleEvidence(IReadOnlyList<FrameFeatures> frames)
    {
        var n = frames.Count;
        var half = (int)(2 * Fps);
        var moving = Prefix(frames, f => f.DiffLow > MovingDiffLow);
        var evidence = new double[n];
        for (var i = 0; i < n; i++)
        {
            var f = frames[i];
            int a = Math.Max(0, i - half), b = Math.Min(n, i + half + 1);
            var share = (double)(moving[b] - moving[a]) / (b - a);
            var e = 6.0 * (share - 0.5);
            if (f.FullRightFill > 0.5) e += 4.0;
            e += Math.Clamp(-EdgeSlope * (f.Edge - 0.035), -5.0, 1.5);
            if (f.StripLowBlack > 0.98) e -= 3.0;
            if (f.NonBlack < 0.05) e -= 1.0; // a black loading screen belongs to the share
            evidence[i] = e;
        }

        return evidence;
    }

    /// <summary>Log-odds per frame, inside one share, that it is a demo rather than slides.</summary>
    internal static double[] DemoEvidence(IReadOnlyList<FrameFeatures> share)
    {
        var small = Math.Log(PSmallDemo) - Math.Log(PSmallSlides);
        var still = Math.Log(1 - PSmallDemo) - Math.Log(1 - PSmallSlides);
        var n = share.Count;
        var half = (int)(2 * Fps);
        var moving = Prefix(share, f => f.DiffLow > MovingDiffLow);
        var evidence = new double[n];
        for (var i = 0; i < n; i++)
        {
            var f = share[i];
            int a = Math.Max(0, i - half), b = Math.Min(n, i + half + 1);
            // Motion in every frame is media playing (a GIF or video on a slide), not interaction.
            var continuous = (double)(moving[b] - moving[a]) / (b - a) >= 0.9;
            var isSmall = f.DiffFrac > 0 && f.DiffBox < 0.5;
            var e = continuous ? 0.0 : isSmall ? small : still;
            // A weak hint from appearance: busy UI has many edges and no dominant background.
            e += 0.02 * ((f.Edge - 0.06) / 0.03) - 0.02 * ((f.DominantShare - 0.85) / 0.1);
            evidence[i] = e;
        }

        return evidence;
    }

    /// <summary>
    /// Moves each slides/demo boundary back to the visual jump that started it. Switching
    /// content is a jump, and the new content is often idle at first, so the evidence lags.
    /// A jump where the letterbox changes (a different source) is preferred.
    /// </summary>
    internal static bool[] Snap(IReadOnlyList<FrameFeatures> share, bool[] path)
    {
        var result = (bool[])path.Clone();
        var n = share.Count;
        var fps = (int)Fps;
        for (var b = 1; b < n; b++)
        {
            if (result[b] == result[b - 1]) continue;
            int lo = Math.Max(1, b - SnapBackFrames), hi = Math.Min(n, b + 3 * fps);

            bool SourceChanged(int t) =>
                Math.Abs(share[Math.Min(n - 1, t + fps)].NonBlack - share[Math.Max(0, t - fps)].NonBlack) > 0.03;

            var candidates = Enumerable.Range(lo, hi - lo).Where(t => share[t].DiffFrac > BigChange).ToList();
            var preferred = candidates.Where(SourceChanged).ToList();
            var pool = preferred.Count > 0 ? preferred : candidates;
            if (pool.Count == 0) continue;

            var jump = pool.MaxBy(t => share[t].DiffFrac);
            if (jump < b)
            {
                for (var t = jump; t < b; t++) result[t] = result[b];
            }
            else if (jump > b)
            {
                for (var t = b; t < jump; t++) result[t] = result[b - 1];
            }
        }

        return result;
    }

    /// <summary>Two-state Viterbi: evidence is the log-odds of state true over false.</summary>
    internal static bool[] Viterbi(IReadOnlyList<double> evidence, Func<int, double> switchCost)
    {
        var n = evidence.Count;
        var back = new (bool From0, bool From1)[n];
        double s0 = 0, s1 = evidence[0];
        for (var t = 1; t < n; t++)
        {
            var cost = switchCost(t);
            var stay0 = s0 >= s1 - cost;
            var stay1 = s1 >= s0 - cost;
            var n0 = stay0 ? s0 : s1 - cost;
            var n1 = stay1 ? s1 : s0 - cost;
            back[t] = (!stay0, stay1); // From0: state-0 came from 1; From1: state-1 came from 1
            s0 = n0;
            s1 = n1 + evidence[t];
        }

        var path = new bool[n];
        var state = s1 > s0;
        for (var t = n - 1; t >= 0; t--)
        {
            path[t] = state;
            if (t > 0) state = state ? back[t].From1 : back[t].From0;
        }

        return path;
    }

    private static int[] Prefix(IReadOnlyList<FrameFeatures> frames, Func<FrameFeatures, bool> predicate)
    {
        var prefix = new int[frames.Count + 1];
        for (var i = 0; i < frames.Count; i++) prefix[i + 1] = prefix[i] + (predicate(frames[i]) ? 1 : 0);
        return prefix;
    }
}
