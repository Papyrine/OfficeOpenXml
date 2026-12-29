/// <summary>
/// Reads a length with a unit, such as 72pt or 2.54cm. The standard names this type ST_UniversalMeasure, and allows it for
/// attributes that are otherwise a number of twips, which are twentieths of a point. Word writes it in strict documents.
/// </summary>
static class UnitLength
{
    // No whitespace or exponents. Decimal also has no rounding errors
    const NumberStyles styles = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint;

    /// <summary>
    /// Gets the length as the text of a whole number of twips. Returns false when the text isn't a length with a unit,
    /// and when it can't fit in any of the types that are read this way.
    /// </summary>
    public static bool TryGetTwips(string text, [NotNullWhen(true)] out string? twips)
    {
        twips = null;

        // Nearly every text is a number, which ends with a digit
        if (text.Length < 3 ||
            text[^1] is >= '0' and <= '9')
        {
            return false;
        }

        var (count, units) = GetUnit(text);

        if (count == 0 ||
            !decimal.TryParse(Number(text), styles, NumberFormatInfo.InvariantInfo, out var length) ||
            System.Math.Abs(length) > int.MaxValue)
        {
            return false;
        }

        // Word writes points with two decimals, which always gives a whole number. It cuts off what is left of any other
        // length, and has 567 twips in a centimeter, so what it reads can be a little less than this.
        var rounded = System.Math.Round(length * count / units, MidpointRounding.AwayFromZero);

        twips = decimal.ToInt64(rounded).ToString(NumberFormatInfo.InvariantInfo);
        return true;
    }

    // The number of twips in a number of units, which are both whole numbers. A pica has two names.
    static (int Twips, int Units) GetUnit(string text) =>
        (text[^2], text[^1]) switch
        {
            ('p', 't') => (20, 1),
            ('p', 'c') or ('p', 'i') => (240, 1),
            ('i', 'n') => (1440, 1),
            ('c', 'm') => (144000, 254),
            ('m', 'm') => (14400, 254),
            _ => default,
        };

#if NET
    static ReadOnlySpan<char> Number(string text) => text.AsSpan(0, text.Length - 2);
#else
    static string Number(string text) => text.Substring(0, text.Length - 2);
#endif
}
