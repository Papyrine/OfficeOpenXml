// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

[DebuggerDisplay("Length = {Length}")]
readonly struct ReadOnlyArray<T> : IEnumerable<T>
{
    [DebuggerBrowsable(DebuggerBrowsableState.RootHidden)]
    readonly T[]? array;

    ReadOnlyArray(T[]? array) => this.array = array;

    public bool IsNull => array is null;

    public bool Any() => Length > 0;

    public ref T this[int index] => ref array![index];

    public int Length => array?.Length ?? 0;

    public Enumerator GetEnumerator() => new(array);

    IEnumerator<T> IEnumerable<T>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    public struct Enumerator : IEnumerator<T>
    {
        readonly T[]? array;
        int index;

        public Enumerator(T[]? array)
        {
            this.array = array;
            index = -1;
        }

        public ref T Current => ref array![index];

        T IEnumerator<T>.Current => Current;

        object IEnumerator.Current => Current!;

        public bool MoveNext() => array is null ? false : ++index < array.Length;

        void IDisposable.Dispose()
        {
        }

        void IEnumerator.Reset()
        {
        }
    }

    public static implicit operator ReadOnlyArray<T>(T[]? array) => new(array);
}
