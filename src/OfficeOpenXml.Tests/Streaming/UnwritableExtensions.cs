static class UnwritableExtensions
{
    /// <summary>
    /// Gives the element an attribute that XML can't have, so writing it throws an <see cref="ArgumentException"/>.
    /// </summary>
    public static T MakeUnwritable<T>(this T element)
        where T : OpenXmlElement
    {
        element.SetAttribute(new("bad name", "", ""));
        return element;
    }
}
