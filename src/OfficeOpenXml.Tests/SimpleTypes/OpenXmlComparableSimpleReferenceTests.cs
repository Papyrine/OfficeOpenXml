// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

namespace OfficeOpenXml.Tests.SimpleTypes
{
    public abstract class OpenXmlComparableSimpleReferenceTests<T>
        where T : class, IComparable, IComparable<T>, IEquatable<T>
    {
        protected OpenXmlComparableSimpleReference<T>? SmallValue1 { get; set; }

        protected OpenXmlComparableSimpleReference<T>? SmallValue2 { get; set; }

        protected OpenXmlComparableSimpleReference<T>? NullValue1 { get; set; }

        protected OpenXmlComparableSimpleReference<T>? NullValue2 { get; set; }

        protected OpenXmlComparableSimpleReference<T>? LargeValue { get; set; }

        protected OpenXmlComparableSimpleReference<T>? NullReference1 { get; } = null;

        protected OpenXmlComparableSimpleReference<T>? NullReference2 { get; } = null;

        [Test]
        public async Task TestValuesAreConsistent()
        {
            await Assert.That(SmallValue1?.Value).IsNotNull();
            await Assert.That(SmallValue2?.Value).IsNotNull();
            await Assert.That(SmallValue2?.Value).IsEqualTo(SmallValue1?.Value);

            await Assert.That(NullValue1).IsNotNull();
            await Assert.That(NullValue2).IsNotNull();

            await Assert.That(NullValue1?.Value).IsNull();
            await Assert.That(NullValue2?.Value).IsNull();

            await Assert.That(LargeValue?.Value).IsNotNull();

            await Assert.That(SmallValue1!.Value!.CompareTo(LargeValue!.Value!) < 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_InstanceFollowsArgumentInSortOrder_PositiveValueReturned()
        {
            await Assert.That(LargeValue?.CompareTo(SmallValue1) > 0).IsTrue();
            await Assert.That(LargeValue?.CompareTo((object?)SmallValue1) > 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_SameSortOrder_ZeroReturned()
        {
            await Assert.That(LargeValue?.CompareTo(LargeValue)).IsEqualTo(0);
            await Assert.That(LargeValue?.CompareTo((object?)LargeValue)).IsEqualTo(0);
        }

        [Test]
        public async Task CompareTo_InstancePrecedesArgumentInSortOrder_NegativeValueReturned()
        {
            await Assert.That(SmallValue1?.CompareTo(LargeValue) < 0).IsTrue();
            await Assert.That(SmallValue1?.CompareTo((object?)LargeValue) < 0).IsTrue();
        }

        [Test]
        public async Task CompareTo_ArgumentIsNull_PositiveValueReturned()
        {
            await Assert.That(SmallValue1?.CompareTo(null) > 0).IsTrue();
            await Assert.That(SmallValue1?.CompareTo((object?)null) > 0).IsTrue();
        }

        [Test]
        public void CompareTo_ArgumentIncompatible_ExceptionThrown() => Assert.ThrowsExactly<ArgumentException>(() => _ = SmallValue1?.CompareTo(1));

        [Test]
        public async Task Equals_DifferentValues_EqualsIsFalse()
        {
            await Assert.That(SmallValue1?.Equals(LargeValue)).IsFalse();
            await Assert.That(SmallValue1?.Equals(NullValue1)).IsFalse();
            await Assert.That(NullValue1?.Equals(SmallValue1)).IsFalse();
        }

        [Test]
        public async Task Equals_EqualValues_EqualsIsTrue()
        {
            await Assert.That(SmallValue1?.Equals(SmallValue1)).IsTrue();
            await Assert.That(SmallValue1?.Equals(SmallValue2)).IsTrue();
            await Assert.That(NullValue1?.Equals(NullValue2)).IsTrue();
        }

        [Test]
        public async Task Equals_NullValue_EqualsIsFalse()
        {
            await Assert.That(SmallValue1?.Equals(null)).IsFalse();
            await Assert.That(NullValue1?.Equals(null)).IsFalse();
        }

        [Test]
        public async Task GetHashCode_DifferentValues_HashCodesAreNotEqual()
        {
            await Assert.That(LargeValue?.GetHashCode()).IsNotEqualTo(SmallValue1?.GetHashCode());
            await Assert.That(NullValue1?.GetHashCode()).IsNotEqualTo(SmallValue1?.GetHashCode());
        }

        [Test]
        public async Task GetHashCode_EqualValues_HashCodesAreEqual()
        {
            await Assert.That(SmallValue2?.GetHashCode()).IsEqualTo(SmallValue1?.GetHashCode());
            await Assert.That(NullValue2?.GetHashCode()).IsEqualTo(NullValue1?.GetHashCode());
        }

        [Test]
        public async Task Operators_Equality()
        {
            await Assert.That(SmallValue1 == SmallValue2).IsTrue();
            await Assert.That(SmallValue1 == LargeValue).IsFalse();
            await Assert.That(SmallValue1 == NullValue1).IsFalse();
            await Assert.That(SmallValue1 == NullReference1).IsFalse();
            await Assert.That(NullReference1 == SmallValue1).IsFalse();
            await Assert.That(NullReference1 == NullReference2).IsTrue();

            await Assert.That(SmallValue1 != SmallValue2).IsFalse();
            await Assert.That(SmallValue1 != LargeValue).IsTrue();
            await Assert.That(SmallValue1 != NullReference1).IsTrue();
            await Assert.That(NullReference1 != NullReference2).IsFalse();
        }

        [Test]
        public async Task Equals_Object()
        {
            await Assert.That(SmallValue1!.Equals((object?)SmallValue1)).IsTrue();
            await Assert.That(SmallValue1!.Equals((object?)SmallValue2)).IsTrue();
            await Assert.That(SmallValue1!.Equals((object?)LargeValue)).IsFalse();
            await Assert.That(SmallValue1!.Equals((object?)SmallValue2!.Value)).IsTrue();
            await Assert.That(SmallValue1!.Equals((object?)LargeValue!.Value)).IsFalse();
            await Assert.That(SmallValue1!.Equals((object?)null)).IsFalse();
            await Assert.That(SmallValue1!.Equals(new object())).IsFalse();
        }

        [Test]
        public async Task CompareTo_Value()
        {
            await Assert.That(SmallValue1!.CompareTo(SmallValue2!.Value)).IsEqualTo(0);
            await Assert.That(SmallValue1!.CompareTo(LargeValue!.Value)).IsNegative();
            await Assert.That(LargeValue!.CompareTo(SmallValue1!.Value)).IsPositive();
        }

        [Test]
        public async Task Operators_ValidValues_CorrectComparisons()
        {
            await Assert.That(SmallValue2).IsEqualTo(SmallValue1);
            await Assert.That(NullValue2).IsEqualTo(NullValue1);
            await Assert.That(NullReference2).IsEqualTo(NullReference1);

            await Assert.That(LargeValue).IsNotEqualTo(SmallValue1);
            await Assert.That(NullValue1).IsNotEqualTo(SmallValue1);
            await Assert.That(SmallValue1).IsNotEqualTo(NullReference1);
            await Assert.That(LargeValue).IsNotEqualTo(NullReference1);
            await Assert.That(NullValue1).IsNotEqualTo(NullReference1);

            await Assert.That(SmallValue1 <= SmallValue2).IsTrue();
            await Assert.That(SmallValue1 <= LargeValue).IsTrue();
            await Assert.That(NullReference1 <= SmallValue2).IsTrue();
            await Assert.That(NullReference1 <= LargeValue).IsTrue();

            await Assert.That(SmallValue1 < LargeValue).IsTrue();
            await Assert.That(NullReference1 < LargeValue).IsTrue();

            await Assert.That(SmallValue2 >= SmallValue1).IsTrue();
            await Assert.That(LargeValue >= SmallValue1).IsTrue();
            await Assert.That(SmallValue2 >= NullReference1).IsTrue();
            await Assert.That(LargeValue >= NullReference1).IsTrue();

            await Assert.That(LargeValue > SmallValue1).IsTrue();
            await Assert.That(LargeValue > NullReference1).IsTrue();
        }
    }
}
