using OfficeOpenXml.Linq;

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
}
