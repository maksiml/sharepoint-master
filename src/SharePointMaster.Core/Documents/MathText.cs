using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace SharePointMaster.Core.Documents;

/// <summary>
/// Turns an equation in Office Math markup (OMML), which Word for the web keeps in the page, into
/// linear text such as <c>a^2+b^2=c^2</c>.
/// </summary>
public static class MathText
{
    private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    public static string? Linear(string omml)
    {
        try
        {
            var root = XElement.Parse(omml);
            var text = Node(root).Trim();
            return text.Length == 0 ? null : text;
        }
        catch (XmlException)
        {
            return null;
        }
    }

    private static string Node(XElement e)
    {
        if (e.Name.Namespace != M) return Children(e);
        return e.Name.LocalName switch
        {
            "t" => e.Value,
            "sSup" => Part(e, "e") + "^" + Group(Part(e, "sup")),
            "sSub" => Part(e, "e") + "_" + Group(Part(e, "sub")),
            "sSubSup" => Part(e, "e") + "_" + Group(Part(e, "sub")) + "^" + Group(Part(e, "sup")),
            "sPre" => "_" + Group(Part(e, "sub")) + "^" + Group(Part(e, "sup")) + Part(e, "e"),
            "f" => Group(Part(e, "num")) + "/" + Group(Part(e, "den")),
            "rad" => Part(e, "deg") is { Length: > 0 } degree ? $"√({degree}&{Part(e, "e")})" : "√" + Group(Part(e, "e")),
            "d" => Delimited(e),
            "nary" => Nary(e),
            "func" => Part(e, "fName") + " " + Part(e, "e"),
            "acc" or "bar" or "groupChr" or "borderBox" or "box" or "limLow" or "limUpp" => Children(e),
            "rPr" or "ctrlPr" or "sSupPr" or "sSubPr" or "sSubSupPr" or "fPr" or "radPr" or "dPr" or "naryPr"
                or "funcPr" or "oMathParaPr" or "accPr" or "barPr" or "boxPr" or "eqArrPr" or "mPr" => "",
            _ => Children(e),
        };
    }

    private static string Children(XElement e)
    {
        var sb = new StringBuilder();
        foreach (var child in e.Elements()) sb.Append(Node(child));
        return sb.ToString();
    }

    private static string Part(XElement e, string name) => e.Element(M + name) is { } part ? Children(part) : "";

    /// <summary>More than one character needs brackets to stay unambiguous: a^(2n).</summary>
    private static string Group(string text) => text.Length <= 1 ? text : "(" + text + ")";

    private static string Delimited(XElement e)
    {
        var properties = e.Element(M + "dPr");
        string Chr(string name, string fallback) => properties?.Element(M + name)?.Attribute(M + "val")?.Value ?? fallback;
        var parts = e.Elements(M + "e").Select(Children);
        return Chr("begChr", "(") + string.Join(Chr("sepChr", "|"), parts) + Chr("endChr", ")");
    }

    private static string Nary(XElement e)
    {
        var symbol = e.Element(M + "naryPr")?.Element(M + "chr")?.Attribute(M + "val")?.Value ?? "∫";
        var sub = Part(e, "sub");
        var sup = Part(e, "sup");
        return symbol + (sub.Length > 0 ? "_" + Group(sub) : "") + (sup.Length > 0 ? "^" + Group(sup) : "") + " " + Part(e, "e");
    }
}
