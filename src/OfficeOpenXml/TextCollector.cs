/// <summary>
/// Puts a text together from its parts. A text with one part is that part, so only a second one needs a
/// <see cref="StringBuilder"/>. Pass it by reference, because adding to a copy is lost.
/// </summary>
struct TextCollector
{
    string? first;
    StringBuilder? builder;

    public void Add(string? text)
    {
        if (text.IsNullOrEmpty())
        {
            return;
        }

        if (builder is not null)
        {
            builder.Append(text);
        }
        else if (first is null)
        {
            first = text;
        }
        else
        {
            builder = new(first);
            builder.Append(text);
        }
    }

    public override readonly string ToString() => builder?.ToString() ?? first ?? string.Empty;
}
