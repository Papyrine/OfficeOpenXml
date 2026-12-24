#nullable enable

public static class ModuleInitializer
{
    [ModuleInitializer]
    public static void Initialize() =>
        VerifyOpenXml.Initialize();
}
