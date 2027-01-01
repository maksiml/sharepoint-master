namespace SharePointMaster.Core.Documents;

/// <summary>
/// Tables used for layout rather than for data. Forms and templates in Word are often built as a
/// table holding other tables, lists and whole sections of text. Markdown tables hold one line per
/// cell and cannot nest, so such a table is written as its contents instead.
/// </summary>
internal static class Layout
{
    /// <summary>
    /// Replaces each layout table with its contents, at every depth. A layout table is one where
    /// every row is a single full-width cell (a one-column table), or where a full-width row holds
    /// what a Markdown table cell cannot: a nested table, a list, a heading or several paragraphs.
    /// Its full-width rows become ordinary blocks, and each run of rows with several cells becomes
    /// a table of its own.
    /// </summary>
    public static IReadOnlyList<Block> Flatten(IReadOnlyList<Block> blocks)
    {
        var result = new List<Block>();
        foreach (var block in blocks)
        {
            if (block is Table table && IsLayout(table)) result.AddRange(Unwrap(table));
            else result.Add(block);
        }

        return result;
    }

    internal static bool IsLayout(Table table)
    {
        if (table.Rows.Count == 0) return false;
        var full = FullWidth(table);
        if (full.All(f => f)) return true;
        return table.Rows.Where((_, r) => full[r]).Any(row => HoldsBlocks(row.Cells[0].Blocks));
    }

    private static IEnumerable<Block> Unwrap(Table table)
    {
        var full = FullWidth(table);
        var segment = new List<TableRow>();
        for (var r = 0; r < table.Rows.Count; r++)
        {
            if (!full[r])
            {
                segment.Add(table.Rows[r]);
                continue;
            }

            if (segment.Count > 0)
            {
                yield return new Table(segment.ToList());
                segment.Clear();
            }

            foreach (var block in Flatten(table.Rows[r].Cells[0].Blocks)) yield return block;
        }

        if (segment.Count > 0) yield return new Table(segment);
    }

    /// <summary>For each row, whether it is one cell across the whole table (none of it covered by a cell from above).</summary>
    private static bool[] FullWidth(Table table)
    {
        var covered = new HashSet<int>();
        var full = new bool[table.Rows.Count];
        for (var r = 0; r < table.Rows.Count; r++)
        {
            full[r] = table.Rows[r].Cells.Count == 1 && !covered.Contains(r);
            foreach (var cell in table.Rows[r].Cells)
            {
                for (var k = 1; k < cell.RowSpan; k++) covered.Add(r + k);
            }
        }

        return full;
    }

    /// <summary>Content a Markdown table cell cannot hold.</summary>
    private static bool HoldsBlocks(IReadOnlyList<Block> blocks) =>
        blocks.Any(b => b is Table)
        || blocks.OfType<Paragraph>().Any(p => p.List is not null || p.Kind is ParagraphKind.Heading or ParagraphKind.Title)
        || blocks.OfType<Paragraph>().Count(p => !p.IsEmpty) >= 2;
}
