#nullable enable

/// <summary>
/// Finds files of this repository from the folder the tests run in.
/// </summary>
static class RepositoryFolder
{
    static readonly string root = Find();

    public static string PathOf(string relative) =>
        Path.Combine(root, relative);

    static string Find()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory != null)
        {
            if (Directory.Exists(Path.Combine(directory.FullName, "src", "OfficeOpenXml")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new DirectoryNotFoundException("Could not find the repository from the test output folder.");
    }
}
