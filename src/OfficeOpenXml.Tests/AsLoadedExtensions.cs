/// <summary>
/// Whether saving a part that was only loaded would write it because of a value. The library compares each value with the
/// last save of its part instead.
/// </summary>
static class AsLoadedExtensions
{
    extension(OpenXmlSimpleType value)
    {
        public bool IsAsLoaded => !value.IsChangedSince(SaveNumber.First);
    }

    extension(MarkupCompatibilityAttributes attributes)
    {
        public bool IsAsLoaded => !attributes.IsChangedSince(SaveNumber.First);
    }
}
