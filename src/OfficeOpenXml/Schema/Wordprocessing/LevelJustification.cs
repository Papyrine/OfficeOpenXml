namespace OfficeOpenXml.Wordprocessing;

public partial class LevelJustification
{
    static readonly Dictionary<string, string> attributeMap = new(StringComparer.Ordinal)
    {
        { "start", "left" },
        { "end", "right" },
    };

    /// <remarks>
    /// As for <see cref="Justification"/>, which has the same type in the standard
    /// </remarks>
    private protected override bool StrictTranslateAttribute(in OpenXmlQualifiedName qname, string? value)
    {
        if (value is not null && attributeMap.TryGetValue(value, out var result))
        {
            value = result;
        }

        return base.StrictTranslateAttribute(qname, value);
    }
}
