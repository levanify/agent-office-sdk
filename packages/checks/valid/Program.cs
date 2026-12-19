using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365) { MaxNumberOfErrors = 5000 };
foreach (var path in Directory.EnumerateFiles("/files", "*", SearchOption.AllDirectories).Order())
{
    var kind = Path.GetExtension(path).ToLowerInvariant();
    if (kind is not (".xlsx" or ".xlsm" or ".pptx" or ".docx" or ".potx" or ".dotx" or ".xltx")) continue;
    try
    {
        using OpenXmlPackage file = kind switch
        {
            ".xlsx" or ".xlsm" or ".xltx" => SpreadsheetDocument.Open(path, false),
            ".pptx" or ".potx" => PresentationDocument.Open(path, false),
            _ => WordprocessingDocument.Open(path, false),
        };
        var faults = validator.Validate(file)
            .Select(e => new { rule = $"{e.Id} {e.Node?.LocalName}", part = e.Part?.Uri.OriginalString ?? "", at = Regex.Replace(e.Path?.XPath ?? "", @"\[\d+\]", ""), where = e.Path?.XPath, says = e.Description })
            .GroupBy(e => (e.rule, e.part, e.at))
            .Select(g => new { g.Key.rule, g.Key.part, g.Key.at, count = g.Count(), g.First().where, g.First().says }).ToArray();
        Console.WriteLine(JsonSerializer.Serialize(new { file = Path.GetRelativePath("/files", path), faults }));
    }
    catch (Exception e)
    {
        Console.WriteLine(JsonSerializer.Serialize(new { file = Path.GetRelativePath("/files", path), broken = e.GetType().Name, says = e.Message }));
    }
}
