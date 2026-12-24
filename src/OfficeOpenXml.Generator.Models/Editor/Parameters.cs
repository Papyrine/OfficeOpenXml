// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class Parameters : IEnumerable<(string ParamName, string Message)>
{
    readonly List<(string, string)> parameters = [];

    public void Add(string name, string message) => parameters.Add((name, message));

    public int Count => parameters.Count;

    public IEnumerator<(string ParamName, string Message)> GetEnumerator() => parameters.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
