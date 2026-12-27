using System.Reflection;

namespace OfficeOpenXml.Linq.Tests;

public class NameFieldTests
{
    // When one of the fields can't be set, using any other field of the same class throws
    [Test]
    public async Task EveryFieldIsSet()
    {
        var fields = typeof(W).Assembly
            .GetExportedTypes()
            .Where(_ => _.Namespace == typeof(W).Namespace)
            .SelectMany(_ => _.GetFields(BindingFlags.Public | BindingFlags.Static))
            .ToList();

        await Assert.That(fields).IsNotEmpty();

        var problems = new List<string>();
        foreach (var field in fields)
        {
            try
            {
                if (field.GetValue(null) is null)
                {
                    problems.Add($"{field.DeclaringType!.Name}.{field.Name} is null");
                }
            }
            catch (Exception exception)
            {
                problems.Add($"{field.DeclaringType!.Name}.{field.Name}: {exception.GetBaseException().Message}");
            }
        }

        await Assert.That(problems).IsEmpty();
    }

    // It is obsolete, and using it is an error, so only reflection can read it
    [Test]
    public async Task ObsoleteFieldHasTheNamespaceOfItsClass()
    {
        var field = typeof(P188).GetField("ext")!;

        await Assert.That(field.GetValue(null)).IsEqualTo(P188.p188 + "ext");
    }
}
