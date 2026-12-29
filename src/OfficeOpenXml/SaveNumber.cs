/// <summary>
/// Numbers the saves of all parts in the process. An attribute value doesn't know its element, and elements in several
/// documents can share one. So a value that is changed keeps the current number, and each part compares it with the
/// number that its own last save started.
/// </summary>
static class SaveNumber
{
    /// <summary>
    /// The number of a value that is as it was loaded. It comes before every save.
    /// </summary>
    public const int Loaded = 0;

    /// <summary>
    /// The number until the first save. A part that was only loaded has to be written when a value has this one or a
    /// later one.
    /// </summary>
    public const int First = 1;

    // Values keep three flags in the same int. This is half of what that leaves, so that threads that get here at the same
    // time can't exceed it.
    const int limit = int.MaxValue / 16;

    static int current = First;

    public static int Current => Volatile.Read(ref current);

    /// <summary>
    /// Starts the next number. Values that were changed before this have an earlier one. Returns false when there are no
    /// numbers left, which is after 134 million saves. Parts can't tell then that they were saved.
    /// </summary>
    public static bool TryStartNext(out int number)
    {
        if (Current >= limit)
        {
            number = 0;
            return false;
        }

        number = Interlocked.Increment(ref current);
        return true;
    }
}
