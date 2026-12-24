// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Globalization;

readonly struct CultureInfoTester : IDisposable
{
    readonly CultureInfo old;

    public CultureInfoTester(string desired)
    {
        old = Thread.CurrentThread.CurrentCulture;
        Thread.CurrentThread.CurrentCulture = new(desired);
    }

    public void Dispose() => Thread.CurrentThread.CurrentCulture = old;
}
