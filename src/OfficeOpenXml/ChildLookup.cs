/// <summary>
/// What a composite element keeps to find its children faster than by reading its list from the first one. It only
/// speeds things up, so threads that only read the elements can replace each other's values.
/// </summary>
sealed class ChildLookup
{
    /// <summary>
    /// How many children a search has to pass before its result is worth keeping.
    /// </summary>
    public const int LongSearch = 16;

    // Where the last child was found in the array
    int position;

    /// <summary>
    /// Gets or sets the children in order. It is created when a child is read by index or when several are searched for,
    /// and discarded when the children change.
    /// </summary>
    public OpenXmlElement[]? Children { get; set; }

    /// <summary>
    /// Gets or sets the child that the last long search found. It can have been moved to another parent since.
    /// </summary>
    public OpenXmlElement? Near { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether there was a long search since the children last changed.
    /// </summary>
    public bool WasSearched { get; set; }

    /// <summary>
    /// Finds the child before one that isn't the first, when there is an array of the children. Those near the last one
    /// that was found are tried first, in both directions.
    /// </summary>
    public bool TryGetBefore(OpenXmlElement child, [NotNullWhen(true)] out OpenXmlElement? previous)
    {
        if (Children is { } children)
        {
            var start = position;

            for (var distance = 0; distance < children.Length; distance++)
            {
                var after = start + distance;
                var before = start - distance;

                if (after < children.Length && children[after] == child)
                {
                    return Found(children, after, out previous);
                }

                if (before >= 0 && before < children.Length && children[before] == child)
                {
                    return Found(children, before, out previous);
                }
            }
        }

        previous = null;
        return false;
    }

    bool Found(OpenXmlElement[] children, int index, [NotNullWhen(true)] out OpenXmlElement? previous)
    {
        position = index;
        previous = index == 0 ? null : children[index - 1];
        return previous is not null;
    }

    /// <summary>
    /// Discards what is wrong after the children changed.
    /// </summary>
    public void Clear()
    {
        Children = null;
        WasSearched = false;
    }

    /// <summary>
    /// Discards what is wrong after a child was removed. The next one to be removed or inserted is often near it, so
    /// the search continues from the one before it.
    /// </summary>
    public void Removed(OpenXmlElement child, OpenXmlElement previous)
    {
        Clear();

        if (Near == child)
        {
            Near = previous;
        }
    }
}
