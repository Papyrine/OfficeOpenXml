#nullable enable

using System.Text.RegularExpressions;
using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;

/// <summary>
/// Records what was validated and every error that was reported, so that a test with many steps can be compared with one snapshot.
/// </summary>
internal sealed class ValidationLog
{
    static readonly Regex _namespaceDeclaration = new(" xmlns(:\\w+)?=\"[^\"]*\"");

    readonly StringBuilder _builder = new();

    public List<ValidationErrorInfo> Validate(OpenXmlValidator validator, OpenXmlElement element) =>
        Add(validator.FileFormat, GetXml(element), validator.Validate(element));

    public List<ValidationErrorInfo> Validate(OpenXmlValidator validator, OpenXmlPart part) =>
        Add(validator.FileFormat, part.Uri, validator.Validate(part));

    public List<ValidationErrorInfo> Validate(OpenXmlValidator validator, OpenXmlPackage package) =>
        Add(validator.FileFormat, package.GetType().Name, validator.Validate(package));

    public List<ValidationErrorInfo> Validate(DocumentValidator validator, OpenXmlElement element) =>
        Add(null, GetXml(element), validator.Validate(element));

    /// <summary>
    /// Validates the element at the top of the stack. The errors stay in the context until it is cleared.
    /// </summary>
    public void Validate(ParticleValidator validator, ValidationContext context)
    {
        validator.Validate(context);
        Add(null, GetXml(context.Stack.Current!.Element!), context.Errors);
    }

    public override string ToString() => _builder.ToString();

    List<ValidationErrorInfo> Add(FileFormatVersions? version, object validated, IEnumerable<ValidationErrorInfo> results)
    {
        if (version is not null)
        {
            _builder.Append(version).Append(": ");
        }

        _builder.Append(validated).Append('\n');

        var errors = results.ToList();
        if (errors.Count == 0)
        {
            _builder.Append("  Valid\n");
        }

        foreach (var error in errors)
        {
            _builder.Append($"  {error.ErrorType} {error.Id}\n");
            _builder.Append($"    {error.Description}\n");
            AddPlace("Node", error.Node, error.Part);
            AddPlace("Related", error.RelatedNode, error.RelatedPart);
        }

        return errors;
    }

    void AddPlace(string name, OpenXmlElement? element, OpenXmlPart? part)
    {
        if (element is null && part is null)
        {
            return;
        }

        _builder.Append($"    {name}: {part?.Uri}{(element is null ? null : new XmlPath(element).XPath)}\n");
    }

    static string GetXml(OpenXmlElement element) => _namespaceDeclaration.Replace(element.OuterXml, string.Empty);
}
