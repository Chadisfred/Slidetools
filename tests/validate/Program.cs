// Checks slides with Microsoft's Open XML validator: dotnet run --project tests/validate <folder>
// A file that breaks these rules is one PowerPoint may refuse to insert or offer to repair.
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var files = Directory.Exists(args.FirstOrDefault()) ? Directory.GetFiles(args[0], "*.pptx").Order().ToArray() : [];
if (files.Length == 0) { Console.WriteLine("No slides to check"); return 1; }
var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
int bad = 0;
foreach (var file in files)
{
    var errors = new List<string>();
    try
    {
        using var deck = PresentationDocument.Open(file, false);
        errors.AddRange(validator.Validate(deck).Where(e => !Known(e)).Select(e => $"{e.Part?.Uri} {e.Path?.XPath}: {e.Description}"));
    }
    catch (Exception e) { errors.Add(e.Message); }
    if (errors.Count == 0) continue;
    bad++;
    Console.WriteLine("  FAIL  " + Path.GetFileName(file));
    foreach (var e in errors.Distinct().Take(10)) Console.WriteLine("        " + e);
}
Console.WriteLine($"\n{files.Length} slides checked, {bad} with problems");
return bad == 0 ? 0 : 1;

// Not the add-in's mistakes: Office itself writes negative chart axis ids, which the published rules
// don't allow, and the live deck in tests/mock-office.js keeps shape tags in data-mock-tags
static bool Known(ValidationErrorInfo e) =>
    e.Description.Contains("'data-mock-tags'") ||
    (e.Description.Contains("UInt32") && e.Path?.XPath is string x && (x.Contains("c:axId") || x.Contains("c:crossAx")));
