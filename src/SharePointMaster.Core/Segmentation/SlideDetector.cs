namespace SharePointMaster.Core.Segmentation;

/// <summary>One stable picture inside a slides segment.</summary>
/// <param name="Number">1 for the first distinct slide, and so on. A slide shown again keeps its number.</param>
/// <param name="Step">0 for the slide as first shown, 1 after the first build (animation step), and so on.</param>
/// <param name="Revisit">The slide was shown earlier in the recording.</param>
/// <param name="Box">The shared content in analysis-frame coordinates (x, y, width, height).</param>
/// <param name="Picture">The state's half-resolution stage picture, for matching slides across segments.</param>
public sealed record SlideState(long StartMs, long EndMs, int Number, int Step, bool Revisit, (int X, int Y, int W, int H) Box,
    byte[] Picture)
{
    /// <summary>Whether two pictures show the same slide (allowing for a pointer or small noise).</summary>
    public static bool SamePicture(byte[] a, byte[] b) => SlideDetector.SharedDiffers(a, b) < SlideDetector.NewStateShare * 2;
}

/// <summary>
/// Finds the slides in a slides segment. Feed it the analysis frames of the segment with
/// <see cref="Add"/>, then call <see cref="Finish"/>. It keeps a half-resolution copy of the stage
/// only for frames that changed, so a long still slide costs one copy.
/// </summary>
public sealed class SlideDetector
{
    private const int Scale = 2;
    private const int SW = (StageGeometry.StageX1 - StageGeometry.StageX0) / Scale;
    private const int SH = (StageGeometry.StageY1 - StageGeometry.StageY0) / Scale;

    /// <summary>A pixel differs when its grey level moved by more than this.</summary>
    private const int PixelDelta = 25;

    /// <summary>Share of pixels that must differ from the current state to start a new one. A moving pointer stays below it; one added line of text exceeds it.</summary>
    public const double NewStateShare = 0.0015;

    /// <summary>A frame is settled when it differs from the previous one by less than this.</summary>
    private const double SettledShare = 0.0005;

    /// <summary>A pixel that changes in at least this share of frames is playing media and is ignored.</summary>
    private const double VolatileShare = 0.3;

    /// <summary>A state must last this long to count; shorter ones are transitions.</summary>
    private const long MinStateMs = 1000;

    /// <summary>A picture that lasts at most this long and then gives way to the one before it is an overlay (a notification).</summary>
    private const long MaxOverlayMs = 10_000;

    private readonly List<(long TimeMs, int Frame)> _timeline = [];
    private readonly List<byte[]> _frames = [];
    private readonly List<(int X, int Y, int W, int H)> _boxes = [];

    public void Add(long timeMs, byte[] frame)
    {
        var small = Downsample(frame);
        if (_frames.Count == 0 || Differs(_frames[^1], small, null, 1) > 0)
        {
            _frames.Add(small);
            _boxes.Add(ContentBox(frame));
        }

        _timeline.Add((timeMs, _frames.Count - 1));
    }

    public IReadOnlyList<SlideState> Finish(long endMs)
    {
        if (_timeline.Count == 0) return [];
        var mask = VolatileMask();

        // 1. Stable states: a run of frames that match one reference picture.
        var states = new List<(long Start, long End, int Frame)>();
        var reference = _timeline[0].Frame;
        var stateStart = _timeline[0].TimeMs;
        var departedAt = -1L;
        for (var i = 1; i < _timeline.Count; i++)
        {
            var (time, frame) = _timeline[i];
            if (frame == reference) { departedAt = -1; continue; }

            var fromReference = Differs(_frames[reference], _frames[frame], mask, PixelDelta);
            if (fromReference < NewStateShare) { departedAt = -1; continue; }
            if (departedAt < 0) departedAt = time;

            // Wait for the picture to settle before taking it as the new reference.
            var previous = _timeline[i - 1].Frame;
            var settled = previous == frame || Differs(_frames[previous], _frames[frame], mask, PixelDelta) < SettledShare;
            if (!settled) continue;

            states.Add((stateStart, departedAt, reference));
            reference = frame;
            stateStart = departedAt;
            departedAt = -1;
        }

        states.Add((stateStart, endMs, reference));

        // Drop transitional states; the neighbour before absorbs their time. The first frames
        // of a share are often half-drawn; they belong to the slide that follows.
        if (states.Count > 1 && states[0].End - states[0].Start < MinStateMs)
        {
            states[1] = (states[0].Start, states[1].End, states[1].Frame);
            states.RemoveAt(0);
        }

        var kept = new List<(long Start, long End, int Frame)>();
        foreach (var s in states)
        {
            if (s.End - s.Start < MinStateMs && kept.Count > 0)
            {
                kept[^1] = (kept[^1].Start, s.End, kept[^1].Frame);
                continue;
            }

            if (kept.Count > 0 && Differs(_frames[kept[^1].Frame], _frames[s.Frame], mask, PixelDelta) < NewStateShare)
            {
                kept[^1] = (kept[^1].Start, s.End, kept[^1].Frame);
                continue;
            }

            kept.Add(s);
        }

        // Overlays: A, X, A again with X short is a notification or pop-up over slide A.
        for (var k = 1; k + 1 < kept.Count;)
        {
            var (a, x, again) = (kept[k - 1], kept[k], kept[k + 1]);
            if (x.End - x.Start <= MaxOverlayMs
                && ChangedBoxShare(_frames[a.Frame], _frames[x.Frame], mask) < 0.15
                && Differs(_frames[a.Frame], _frames[again.Frame], mask, PixelDelta) < NewStateShare)
            {
                kept[k - 1] = (a.Start, again.End, a.Frame);
                kept.RemoveRange(k, 2);
                k = Math.Max(1, k - 1);
                continue;
            }

            k++;
        }

        // Loading screens (black with a little text) are not slides.
        for (var k = 0; k < kept.Count;)
        {
            if (NonBlackShare(_frames[kept[k].Frame]) >= 0.05) { k++; continue; }
            if (k > 0 && k + 1 < kept.Count) kept[k - 1] = (kept[k - 1].Start, kept[k + 1].Start, kept[k - 1].Frame);
            kept.RemoveAt(k);
        }

        // 2. Builds, new slides and slides shown again.
        var result = new List<SlideState>();
        var seen = new List<(int Number, int Step, int Frame)>();
        var number = 0;
        var step = 0;
        var maxNumber = 0;
        for (var k = 0; k < kept.Count; k++)
        {
            var (start, end, frame) = kept[k];
            var revisit = false;
            if (k == 0)
            {
                number = maxNumber = 1;
                step = 0;
            }
            else if (IsBuild(_frames[kept[k - 1].Frame], _frames[frame], mask))
            {
                step++;
            }
            else
            {
                (int Number, int Step)? match = null;
                foreach (var s in seen)
                {
                    if (s.Number != number && Differs(_frames[s.Frame], _frames[frame], mask, PixelDelta) < NewStateShare)
                    {
                        match = (s.Number, s.Step);
                        break;
                    }
                }

                if (match is { } m)
                {
                    (number, step) = m;
                    revisit = true;
                }
                else
                {
                    number = ++maxNumber;
                    step = 0;
                }
            }

            seen.Add((number, step, frame));
            result.Add(new SlideState(start, end, number, step, revisit, _boxes[frame], _frames[frame]));
        }

        return result;
    }

    /// <summary>
    /// A build adds to the slide: the pixels that changed were plain background before, and
    /// only part of the slide changed. A new slide also replaces what was there.
    /// </summary>
    private static bool IsBuild(byte[] before, byte[] after, bool[]? mask)
    {
        var histogram = new int[256];
        for (var i = 0; i < before.Length; i++)
        {
            if (mask is null || !mask[i]) histogram[before[i]]++;
        }

        var background = Array.IndexOf(histogram, histogram.Max());
        long changed = 0, wasBackground = 0, valid = 0;
        for (var i = 0; i < before.Length; i++)
        {
            if (mask is not null && mask[i]) continue;
            valid++;
            if (Math.Abs(before[i] - after[i]) <= PixelDelta) continue;
            changed++;
            if (Math.Abs(before[i] - background) <= 12) wasBackground++;
        }

        if (changed == 0 || valid == 0) return false;
        return (double)changed / valid < 0.2 && (double)wasBackground / changed >= 0.8;
    }

    private bool[] VolatileMask()
    {
        var counts = new int[SW * SH];
        for (var i = 1; i < _timeline.Count; i++)
        {
            int a = _timeline[i - 1].Frame, b = _timeline[i].Frame;
            if (a == b) continue;
            var fa = _frames[a];
            var fb = _frames[b];
            for (var p = 0; p < counts.Length; p++)
            {
                if (Math.Abs(fa[p] - fb[p]) > PixelDelta) counts[p]++;
            }
        }

        var pairs = Math.Max(1, _timeline.Count - 1);
        var mask = new bool[counts.Length];
        for (var p = 0; p < counts.Length; p++) mask[p] = counts[p] >= VolatileShare * pairs && counts[p] >= 6;
        return mask;
    }

    internal static double SharedDiffers(byte[] a, byte[] b) => Differs(a, b, null, PixelDelta);

    /// <summary>Area of the box around the pixels that differ, as a share of the picture: small for a pop-up.</summary>
    private static double ChangedBoxShare(byte[] a, byte[] b, bool[]? mask)
    {
        int minX = SW, maxX = -1, minY = SH, maxY = -1;
        for (var i = 0; i < a.Length; i++)
        {
            if ((mask is not null && mask[i]) || Math.Abs(a[i] - b[i]) <= PixelDelta) continue;
            int x = i % SW, y = i / SW;
            if (x < minX) minX = x;
            if (x > maxX) maxX = x;
            if (y < minY) minY = y;
            if (y > maxY) maxY = y;
        }

        return maxX < 0 ? 0 : (double)(maxX - minX + 1) * (maxY - minY + 1) / a.Length;
    }

    private static double NonBlackShare(byte[] frame)
    {
        var count = 0;
        foreach (var v in frame) if (v >= StageGeometry.Black) count++;
        return (double)count / frame.Length;
    }

    private static double Differs(byte[] a, byte[] b, bool[]? mask, int delta)
    {
        long hit = 0, valid = 0;
        for (var i = 0; i < a.Length; i++)
        {
            if (mask is not null && mask[i]) continue;
            valid++;
            if (Math.Abs(a[i] - b[i]) > delta) hit++;
        }

        return valid == 0 ? 0 : (double)hit / valid;
    }

    private static byte[] Downsample(byte[] frame)
    {
        var small = new byte[SW * SH];
        for (var y = 0; y < SH; y++)
        {
            for (var x = 0; x < SW; x++)
            {
                var fx = StageGeometry.StageX0 + x * Scale;
                var fy = StageGeometry.StageY0 + y * Scale;
                var sum = frame[fy * FrameReader.Width + fx] + frame[fy * FrameReader.Width + fx + 1]
                          + frame[(fy + 1) * FrameReader.Width + fx] + frame[(fy + 1) * FrameReader.Width + fx + 1];
                small[y * SW + x] = (byte)(sum / 4);
            }
        }

        return small;
    }

    /// <summary>The box around the non-black part of the stage: the shared content without its letterbox.</summary>
    internal static (int X, int Y, int W, int H) ContentBox(byte[] frame)
    {
        const int x0 = StageGeometry.StageX0, x1 = StageGeometry.StageX1;
        const int y0 = StageGeometry.StageY0, y1 = StageGeometry.StageY1;
        int minX = x1, maxX = x0 - 1, minY = y1, maxY = y0 - 1;
        for (var y = y0; y < y1; y++)
        {
            var row = 0;
            for (var x = x0; x < x1; x++) if (frame[y * FrameReader.Width + x] >= StageGeometry.Black) row++;
            if (row >= (x1 - x0) / 50) { minY = Math.Min(minY, y); maxY = Math.Max(maxY, y); }
        }

        for (var x = x0; x < x1; x++)
        {
            var column = 0;
            for (var y = y0; y < y1; y++) if (frame[y * FrameReader.Width + x] >= StageGeometry.Black) column++;
            if (column >= (y1 - y0) / 50) { minX = Math.Min(minX, x); maxX = Math.Max(maxX, x); }
        }

        return maxX < minX || maxY < minY
            ? (x0, y0, x1 - x0, y1 - y0)
            : (minX, minY, maxX - minX + 1, maxY - minY + 1);
    }
}
