namespace OfficeOpenXml.Word;

/// <summary>
/// Which definition of a style appended content gets, when both documents define the style.
/// </summary>
public enum AppendStyles
{
    /// <summary>
    /// The appended document looks as it did on its own. A style that differs from the one with the
    /// same name is added under a new name, such as <c>heading 1 (2)</c>, and differences in the
    /// default font and spacing and in the theme are written into the styles that are added.
    /// </summary>
    KeepLook,

    /// <summary>
    /// The appended document takes on the look of the existing one. Styles are matched by name, and
    /// only the ones that are missing are added.
    /// </summary>
    UseExisting
}
