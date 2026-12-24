// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for ListValueTest and is intended
    /// to contain all ListValueTest Unit Tests
    /// </summary>
    public class ListValueTest
    {
        /// <summary>
        /// ListValueSanityTest.
        /// </summary>
        [Test]
        public async Task ListValueSanityTest()
        {
            var target = new ListValue<StringValue>();
            await Assert.That(target.InnerText).IsNull();
            await Assert.That(target.Items).IsNotNull();

            target.Items.Add(new StringValue("Item1"));
            await Assert.That(target.Items).IsNotNull();
            await Assert.That(target.InnerText).IsNotNull();
            await Assert.That(target.Items.First().ToString()).IsEqualTo("Item1");
            await Assert.That((string)target).IsEqualTo("Item1");

            target.Items.Add(new StringValue("Item2"));
            await Assert.That(target.Items).IsNotNull();
            await Assert.That(target.InnerText).IsNotNull();
            await Assert.That(target.Items.ElementAt(1).ToString()).IsEqualTo("Item2");
            await Assert.That(target.ToString()).IsEqualTo("Item1 Item2");

            target.InnerText = "Item3 Item4";
            await Assert.That(target.Items).IsNotNull();
            await Assert.That(target.InnerText).IsNotNull();
            await Assert.That(target.Items.Count).IsEqualTo(2);
            await Assert.That(target.Items.First().ToString()).IsEqualTo("Item3");
            await Assert.That(target.Items.ElementAt(1).ToString()).IsEqualTo("Item4");

            var target2 = new ListValue<StringValue>(target);
            await Assert.That(target2.Items).IsNotNull();
            await Assert.That(target2.InnerText).IsNotNull();
            await Assert.That(target2.Items.Count).IsEqualTo(2);
            await Assert.That(target2.Items.First().ToString()).IsEqualTo("Item3");
            await Assert.That(target2.Items.ElementAt(1).ToString()).IsEqualTo("Item4");
        }
    }
}
