using System.Text;
using SharePointMaster.Core.Media;

namespace SharePointMaster.Core.Documents;

public sealed record DocumentExport(string Folder, string MarkdownPath, MarkdownResult Result);

/// <summary>
/// Writes a document as a folder Obsidian can open: <c>&lt;name&gt;/&lt;name&gt;.md</c> and the
/// pictures in <c>&lt;name&gt;/images/</c>.
/// </summary>
public static class DocumentExporter
{
    public static DocumentExport Write(DocumentCapture capture, string? outDir, MarkdownOptions options)
    {
        var result = MarkdownWriter.Write(WordHtmlParser.Parse(capture), capture, options);
        var name = MediaPaths.SafeFileName(capture.Title ?? "document");
        var folder = Path.Combine(Path.GetFullPath(string.IsNullOrWhiteSpace(outDir) ? "." : outDir), name);
        Directory.CreateDirectory(folder);

        // Pictures from an earlier run of the same document would otherwise linger.
        var images = Path.Combine(folder, options.ImageFolder);
        if (Directory.Exists(images))
        {
            foreach (var old in Directory.EnumerateFiles(images, "image-*.*")) File.Delete(old);
        }

        foreach (var image in result.Images)
        {
            var path = Path.Combine(folder, image.RelativePath.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(path, image.Data);
        }

        var markdown = Path.Combine(folder, name + ".md");
        File.WriteAllText(markdown, result.Markdown, new UTF8Encoding(false));
        return new DocumentExport(folder, markdown, result);
    }
}
