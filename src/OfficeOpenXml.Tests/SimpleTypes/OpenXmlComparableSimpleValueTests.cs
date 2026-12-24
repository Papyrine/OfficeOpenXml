// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes
{
    public abstract class OpenXmlComparableSimpleValueTests<T>
        where T : struct, IComparable, IComparable<T>, IEquatable<T>, IConvertible
    {
        protected OpenXmlComparableSimpleValue<T> SmallValue1 { get; set; }

        protected OpenXmlComparableSimpleValue<T> SmallValue2 { get; set; }

        protected OpenXmlComparableSimpleValue<T> LargeValue { get; set; }

        protected abstract T[] Values { get; }

        protected abstract OpenXmlComparableSimpleValue<T> Create(T input);

        [Test]
        public async Task TestValuesAreConsistent()
        {
            await Assert.That(SmallValue1?.Value).IsNotNull();
            await Assert.That(SmallValue2?.Value).IsNotNull();
            await Assert.That(SmallValue2.Value).IsEqualTo(SmallValue1.Value);

            await Assert.That(LargeValue?.Value).IsNotNull();

            await Assert.That(SmallValue1.Value.CompareTo(LargeValue.Value) < 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_InstanceFollowsArgumentInSortOrder_PositiveValueReturned()
        {
            await Assert.That(LargeValue.CompareTo(SmallValue1) > 0).IsTrue();
            await Assert.That(LargeValue.CompareTo((object)SmallValue1) > 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_SameSortOrder_ZeroReturned()
        {
            await Assert.That(LargeValue.CompareTo(LargeValue)).IsEqualTo(0);
            await Assert.That(LargeValue.CompareTo((object)LargeValue)).IsEqualTo(0);
        }

        [Test]
        public async Task CompareTo_InstancePrecedesArgumentInSortOrder_NegativeValueReturned()
        {
            await Assert.That(SmallValue1.CompareTo(LargeValue) < 0).IsTrue();
            await Assert.That(SmallValue1.CompareTo((object)LargeValue) < 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_ArgumentIsNull_PositiveValueReturned()
        {
            await Assert.That(SmallValue1.CompareTo(null) > 0).IsTrue();
            await Assert.That(SmallValue1.CompareTo((object)null) > 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_NoValue()
        {
            var value = Create(default);
            value.InnerText = Guid.NewGuid().ToString();

            await Assert.That(value.HasValue).IsFalse();
            await Assert.That(value.CompareTo(default(T))).IsEqualTo(1);

            foreach (var other in Values)
            {
                await Assert.That(value.CompareTo(other)).IsEqualTo(1);
            }
        }

        [Test]
        public void CompareTo_ArgumentIncompatible_ExceptionThrown() => Assert.ThrowsExactly<ArgumentException>(() => SmallValue1.CompareTo("Some string"));

        [Test]
        public async Task CompareTo_Values()
        {
            var random = new Random();

            foreach (var value in Values)
            {
                var idx = random.Next(0, Values.Length - 1);

                await Assert.That(value.CompareTo(Values[idx])).IsEqualTo(Create(value).CompareTo(Values[idx]));
                await Assert.That(value.Equals(Values[idx])).IsEqualTo(Create(value).Equals(Create(Values[idx])));
                await Assert.That(value.Equals(Values[idx])).IsEqualTo(Create(value).Equals((object)Values[idx]));
            }
        }

        [Test]
        public async Task Equals_DifferentValues_EqualsIsFalse() => await Assert.That(SmallValue1.Equals(LargeValue)).IsFalse();

        [Test]
        public async Task Equals_EqualValues_EqualsIsTrue()
        {
            await Assert.That(SmallValue1.Equals(SmallValue1)).IsTrue();
            await Assert.That(SmallValue1.Equals(SmallValue2)).IsTrue();
        }

        [Test]
        public async Task Equals_NullValue_EqualsIsFalse()
        {
            await Assert.That(SmallValue1.Equals(null)).IsFalse();
            await Assert.That(LargeValue.Equals(null)).IsFalse();
        }

        [Test]
        public async Task Equals_NoValue()
        {
            var value = Create(default);
            value.InnerText = Guid.NewGuid().ToString();

            await Assert.That(value.HasValue).IsFalse();

            foreach (var other in Values)
            {
                await Assert.That(value.Equals(other)).IsFalse();
            }
        }

        [Test]
        public async Task Equality_Values()
        {
            var random = new Random();

            foreach (var value in Values)
            {
                var idx = random.Next(0, Values.Length - 1);

                await Assert.That(value.Equals(Values[idx])).IsEqualTo(Create(value).Equals(Values[idx]));
                await Assert.That(value.Equals(Values[idx])).IsEqualTo(Create(value).Equals(Create(Values[idx])));
                await Assert.That(value.Equals(Values[idx])).IsEqualTo(Create(value).Equals((object)Values[idx]));
            }
        }

        [Test]
        public async Task GetHashCode_DifferentValues_HashCodesAreNotEqual() => await Assert.That(LargeValue.GetHashCode()).IsNotEqualTo(SmallValue1.GetHashCode());

        [Test]
        public async Task GetHashCode_EqualValues_HashCodesAreEqual() => await Assert.That(SmallValue2.GetHashCode()).IsEqualTo(SmallValue1.GetHashCode());

        [Test]
        public async Task Operators_Equality()
        {
            OpenXmlComparableSimpleValue<T> nothing = null;

            await Assert.That(SmallValue1 == SmallValue2).IsTrue();
            await Assert.That(SmallValue1 == LargeValue).IsFalse();
            await Assert.That(SmallValue1 == nothing).IsFalse();
            await Assert.That(nothing == SmallValue1).IsFalse();

            await Assert.That(SmallValue1 != SmallValue2).IsFalse();
            await Assert.That(SmallValue1 != LargeValue).IsTrue();
            await Assert.That(nothing != SmallValue1).IsTrue();

            await Assert.That(nothing < SmallValue1).IsTrue();
            await Assert.That(nothing <= SmallValue1).IsTrue();
            await Assert.That(nothing > SmallValue1).IsFalse();
            await Assert.That(nothing >= SmallValue1).IsFalse();
        }

        [Test]
        public async Task Equals_Object()
        {
            await Assert.That(SmallValue1.Equals((object)SmallValue1)).IsTrue();
            await Assert.That(SmallValue1.Equals((object)SmallValue2)).IsTrue();
            await Assert.That(SmallValue1.Equals((object)LargeValue)).IsFalse();
            await Assert.That(SmallValue1.Equals((object)SmallValue2.Value)).IsTrue();
            await Assert.That(SmallValue1.Equals((object)LargeValue.Value)).IsFalse();
            await Assert.That(SmallValue1.Equals((object)null)).IsFalse();
            await Assert.That(SmallValue1.Equals(new object())).IsFalse();
        }

        [Test]
        public async Task Operators_ValidValues_CorrectComparisons()
        {
            await Assert.That(SmallValue2).IsEqualTo(SmallValue1);

            await Assert.That(LargeValue).IsNotEqualTo(SmallValue1);

            await Assert.That(SmallValue1 <= SmallValue2).IsTrue();
            await Assert.That(SmallValue1 <= LargeValue).IsTrue();

            await Assert.That(SmallValue1 < LargeValue).IsTrue();

            await Assert.That(SmallValue2 >= SmallValue1).IsTrue();
            await Assert.That(LargeValue >= SmallValue1).IsTrue();

            await Assert.That(LargeValue > SmallValue1).IsTrue();
        }
    }
}
