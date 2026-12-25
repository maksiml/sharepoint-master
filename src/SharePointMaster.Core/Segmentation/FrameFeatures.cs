namespace SharePointMaster.Core.Segmentation;

/// <summary>
/// Measurements of one analysis frame. "Stage" is the area where Teams shows shared content or
/// the participant gallery; to its right is the strip with the presenter's video.
/// </summary>
/// <param name="FullRightFill">Share of the top-right corner that is not black. A lone speaker's video fills the whole frame, so this is 1; in the stage layout that corner is black.</param>
/// <param name="StripLowBlack">Share of the strip below the presenter's video that is black. All black when one presenter shares.</param>
/// <param name="Edge">Share of stage pixels on a sharp edge. Screens (text, UI) have many; camera pictures few.</param>
/// <param name="DominantShare">Share of the non-black stage taken by its most common grey level: high for slides with a plain background.</param>
/// <param name="NonBlack">Share of the stage that is not black: below 1 when the content is letterboxed.</param>
/// <param name="DiffFrac">Share of stage pixels that changed clearly (by more than 25 levels) since the previous frame.</param>
/// <param name="DiffLow">Share of stage pixels that changed at all (by more than 4 levels): cameras keep this above zero.</param>
/// <param name="DiffBox">Area of the box around the clearly changed pixels, as a share of the stage.</param>
public readonly record struct FrameFeatures(
    long TimeMs,
    double FullRightFill,
    double StripLowBlack,
    double Edge,
    double DominantShare,
    double NonBlack,
    double DiffFrac,
    double DiffLow,
    double DiffBox);

/// <summary>Regions of the 480 x 270 analysis frame, measured on Teams meeting recordings.</summary>
public static class StageGeometry
{
    public const int StageX0 = 0, StageX1 = 418, StageY0 = 17, StageY1 = 253;

    /// <summary>A grey level below this is treated as black.</summary>
    public const byte Black = 24;

    public const int StagePixels = (StageX1 - StageX0) * (StageY1 - StageY0);
}

/// <summary>Computes <see cref="FrameFeatures"/> for a sequence of frames.</summary>
public sealed class FeatureExtractor
{
    private const int W = FrameReader.Width;
    private readonly byte[] _previous = new byte[FrameReader.Width * FrameReader.Height];
    private bool _hasPrevious;

    public FrameFeatures Next(long timeMs, byte[] frame)
    {
        const int x0 = StageGeometry.StageX0, x1 = StageGeometry.StageX1;
        const int y0 = StageGeometry.StageY0, y1 = StageGeometry.StageY1;
        const byte black = StageGeometry.Black;

        var fullRightFill = Share(frame, 420, 2, 478, 15, v => v >= black);
        var stripLowBlack = Share(frame, 422, 90, 478, 250, v => v < black);

        long edges = 0, count = 0;
        var histogram = new int[16];
        for (var y = y0; y < y1; y++)
        {
            for (var x = x0; x < x1; x++)
            {
                var v = frame[y * W + x];
                count++;
                histogram[v >> 4]++;
                if (x + 1 < x1 && y + 1 < y1)
                {
                    var gradient = Math.Abs(v - frame[y * W + x + 1]) + Math.Abs(v - frame[(y + 1) * W + x]);
                    if (gradient > 40) edges++;
                }
            }
        }

        var nonBlackCount = count - histogram[0];
        var dominant = 0;
        for (var i = 1; i < histogram.Length; i++) dominant = Math.Max(dominant, histogram[i]);

        double diffFrac = 0, diffLow = 0, diffBox = 0;
        if (_hasPrevious)
        {
            long clear = 0, any = 0;
            int minX = W, maxX = -1, minY = FrameReader.Height, maxY = -1;
            for (var y = y0; y < y1; y++)
            {
                for (var x = x0; x < x1; x++)
                {
                    var d = Math.Abs(frame[y * W + x] - _previous[y * W + x]);
                    if (d > 4) any++;
                    if (d > 25)
                    {
                        clear++;
                        if (x < minX) minX = x;
                        if (x > maxX) maxX = x;
                        if (y < minY) minY = y;
                        if (y > maxY) maxY = y;
                    }
                }
            }

            diffFrac = (double)clear / count;
            diffLow = (double)any / count;
            diffBox = maxX < 0 ? 0 : (double)(maxX - minX + 1) * (maxY - minY + 1) / count;
        }

        Buffer.BlockCopy(frame, 0, _previous, 0, frame.Length);
        _hasPrevious = true;

        return new FrameFeatures(timeMs, fullRightFill, stripLowBlack, (double)edges / count,
            nonBlackCount == 0 ? 0 : (double)dominant / nonBlackCount, (double)nonBlackCount / count,
            diffFrac, diffLow, diffBox);
    }

    private static double Share(byte[] frame, int x0, int y0, int x1, int y1, Func<byte, bool> predicate)
    {
        long hit = 0, all = 0;
        for (var y = y0; y < y1; y++)
        {
            for (var x = x0; x < x1; x++)
            {
                all++;
                if (predicate(frame[y * W + x])) hit++;
            }
        }

        return (double)hit / all;
    }
}
