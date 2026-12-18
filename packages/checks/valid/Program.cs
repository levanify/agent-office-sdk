using System.Text.Json;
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
        var faults = validator.Validate(file).GroupBy(e => $"{e.Id} {e.Part?.ContentType} {e.Node?.LocalName}").Select(g => new { rule = g.Key, count = g.Count(), where = g.First().Path?.XPath, says = g.First().Description }).ToArray();
        Console.WriteLine(JsonSerializer.Serialize(new { file = Path.GetRelativePath("/files", path), faults }));
    }
    catch (Exception e)
    {
        Console.WriteLine(JsonSerializer.Serialize(new { file = Path.GetRelativePath("/files", path), broken = e.GetType().Name, says = e.Message }));
    }
}
