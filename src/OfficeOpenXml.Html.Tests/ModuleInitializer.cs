public static class ModuleInitializer
{
    [ModuleInitializer]
    public static void Init()
    {
        VerifierSettings.AddExtraSettings(_ => _.OmitTrailingIndentSpace = true);
        VerifierSettings.DontScrubDateTimes();
        VerifierSettings.DontScrubGuids();
        VerifierSettings.UseSsimForPng();
        VerifyOfficeOpenXml.UseLetterPageSize = false;
        VerifierSettings.Inline(maxLines: 15, applyMaxLinesToExisting: true);
        VerifierSettings.InitializePlugins();
        VerifyOpenXmlConverter.Initialize();
    }
}
