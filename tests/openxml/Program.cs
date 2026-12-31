// Validates .pptx files (and the workbooks embedded in their charts) with Microsoft's Open XML SDK.
// Usage: dotnet run --project tests/openxml -- <file-or-folder> [...]
// Exit code: 0 when every file is valid, 1 otherwise.
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var files = args.SelectMany(a => Directory.Exists(a) ? Directory.GetFiles(a, "*.pptx") : new[] { a }).OrderBy(f => f).ToArray();
if (files.Length == 0)
{
    Console.Error.WriteLine("no .pptx file given");
    return 1;
}

var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
var total = 0;

foreach (var file in files)
{
    var problems = new List<string>();
    try
    {
        using var deck = PresentationDocument.Open(file, false);
        problems.AddRange(Describe(validator.Validate(deck)));
        foreach (var chart in AllParts(deck).OfType<ChartPart>())
        {
            if (chart.EmbeddedPackagePart is null)
            {
                problems.Add($"{chart.Uri}: chart without an embedded workbook");
                continue;
            }
            using var copy = new MemoryStream();
            using (var stream = chart.EmbeddedPackagePart.GetStream()) stream.CopyTo(copy);
            copy.Position = 0;
            using var book = SpreadsheetDocument.Open(copy, false);
            problems.AddRange(Describe(validator.Validate(book)).Select(p => $"{chart.EmbeddedPackagePart.Uri} > {p}"));
        }
    }
    catch (Exception ex)
    {
        problems.Add($"cannot be opened: {ex.GetType().Name}: {ex.Message}");
    }

    Console.WriteLine($"{(problems.Count == 0 ? "ok  " : "FAIL")} {Path.GetFileName(file)}{(problems.Count == 0 ? "" : $" ({problems.Count})")}");
    foreach (var group in problems.GroupBy(p => p)) Console.WriteLine($"     {(group.Count() > 1 ? $"{group.Count()}x " : "")}{group.Key}");
    total += problems.Count;
}

return total == 0 ? 0 : 1;

// The schema wants `notesMasterIdLst` before `sldIdLst`. The library writes it after on purpose: PowerPoint is reported to
// refuse files with the other order (see `makeXmlPresentation` in src/gen-xml.ts), and it opens this one.
static bool IsKnown(ValidationErrorInfo e) =>
    e.Part?.Uri.ToString() == "/ppt/presentation.xml" && e.Description.Contains("notesMasterIdLst");

static IEnumerable<string> Describe(IEnumerable<ValidationErrorInfo> errors) =>
    errors.Where(e => !IsKnown(e)).Select(e => $"{e.Part?.Uri}: {e.Description} [{e.Path?.XPath}]");

static IEnumerable<OpenXmlPart> AllParts(OpenXmlPackage package)
{
    var seen = new HashSet<OpenXmlPart>();
    var queue = new Queue<OpenXmlPart>(package.Parts.Select(p => p.OpenXmlPart));
    while (queue.TryDequeue(out var part))
    {
        if (!seen.Add(part)) continue;
        yield return part;
        foreach (var child in part.Parts) queue.Enqueue(child.OpenXmlPart);
    }
}
