using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

if (args.Length == 0)
{
    Console.Error.WriteLine("usage: ooxml-validate file.pptx [more.pptx...]");
    return 2;
}

var validator = new OpenXmlValidator(FileFormatVersions.Office2016);
int errors = 0;
int fatal = 0;

foreach (var path in args)
{
    try
    {
        using var document = PresentationDocument.Open(path, false);
        foreach (var error in validator.Validate(document))
        {
            errors++;
            Console.WriteLine($"{error.Part?.Uri} | {error.Path?.XPath} | {error.Description}");
        }
    }
    catch (Exception ex)
    {
        fatal++;
        Console.Error.WriteLine($"{path}: {ex.Message}");
    }
}

Console.WriteLine($"errors: {errors}");
if (fatal > 0)
{
    return 2;
}
return errors > 0 ? 1 : 0;
