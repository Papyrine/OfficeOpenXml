/// <summary>
/// Reads the shapes, groups and canvases of Word that have the names of the standard as the classes for those of Word.
/// </summary>
/// <remarks>
/// Word 2010 added them in namespaces of its own, such as <c>wps:wsp</c>, and the classes have those names. The standard then
/// got them too, and has all of them in the namespace of wp, such as <c>wp:wsp</c>. Word 16.0 reads both names in every
/// document. It writes those of the standard in strict documents and its own in any other. The exception is the content
/// of a text box, which is <c>wp:txbxContent</c> in the standard and <c>wne:txbxContent</c> in Word's strict documents.
/// <para>
/// So these elements get the names of Word as they are read, and a strict document that is saved has those. The library
/// writes it as a transitional document anyway.
/// </para>
/// </remarks>
static class StandardShapes
{
    const string textBoxContent = "txbxContent";

    static readonly OpenXmlNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly OpenXmlNamespace word2006 = "http://schemas.microsoft.com/office/word/2006/wordml";
    static readonly OpenXmlNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

    // An element can't have two children with the same name in these, so the order doesn't matter
    static readonly OpenXmlNamespace[] office2010 =
    [
        "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
        "http://schemas.microsoft.com/office/word/2010/wordml",
    ];

    /// <summary>
    /// Creates a child that the parent doesn't have by the name in the standard, but does by the one in Word. Returns null
    /// when it is something else.
    /// </summary>
    public static OpenXmlElement? Create(OpenXmlElement parent, in OpenXmlQualifiedName name)
    {
        if (name.Name == textBoxContent)
        {
            return name.Namespace == drawing || name.Namespace == word2006
                ? parent.ElementFactory(new OpenXmlQualifiedName(word, textBoxContent))
                : null;
        }

        if (name.Namespace != drawing)
        {
            return null;
        }

        foreach (var ns in office2010)
        {
            if (parent.ElementFactory(new OpenXmlQualifiedName(ns, name.Name)) is { } element)
            {
                return element;
            }
        }

        return null;
    }
}
