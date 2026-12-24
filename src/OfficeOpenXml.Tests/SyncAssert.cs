namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// For callbacks that must be synchronous, such as event handlers. TUnit's assertions only run when awaited.
    /// </summary>
    internal static class SyncAssert
    {
        public static void True(bool condition, string message)
        {
            if (!condition)
            {
                Assert.Fail(message);
            }
        }
    }
}
