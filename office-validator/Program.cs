using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using System.Text.Json;

const int limit = 100;
if (args.Length != 1) return 2;
try
{
    var settings = new OpenSettings { MaxCharactersInPart = 64L * 1024 * 1024 };
    using var deck = PresentationDocument.Open(args[0], false, settings);
    var validator = new OpenXmlValidator(FileFormatVersions.Office2019) { MaxNumberOfErrors = limit + 1 };
    var errors = validator.Validate(deck).Take(limit + 1).ToList();
    // Descriptions can echo private slide content. Return locations and rule IDs only.
    string? Short(string? value) => value is { Length: > 240 } ? value[..240] : value;
    var issues = errors.Take(10).Select(e => new {
        rule = Short(e.Id), part = Short(e.Part?.Uri.ToString()), path = Short(e.Path?.XPath)
    });
    Console.Write(JsonSerializer.Serialize(new {
        error_count = Math.Min(limit, errors.Count), truncated = errors.Count > limit, issues
    }));
    return 0;
}
catch (Exception)
{
    // Do not leak input data from parser exceptions or produce a crash dump.
    return 3;
}
