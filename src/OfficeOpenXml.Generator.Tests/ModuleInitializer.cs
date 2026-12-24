using System.Runtime.CompilerServices;

namespace DocumentFormat.OpenXml.Generator.Tests;

internal static class ModuleInitializer
{
    [ModuleInitializer]
    public static void Initialize() => VerifySourceGenerators.Initialize();
}
