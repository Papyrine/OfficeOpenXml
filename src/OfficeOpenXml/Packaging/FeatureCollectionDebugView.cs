// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Features;

sealed class FeatureCollectionDebugView(IFeatureCollection features)
{
    public bool IsReadOnly => features.IsReadOnly;

    public int Revision => features.Revision;

    [DebuggerBrowsable(DebuggerBrowsableState.RootHidden)]
    public FeatureItem[] Items => features.Select(pair => new FeatureItem(pair.Key, pair.Value)).ToArray();

    [DebuggerTypeProxy(typeof(FeatureItemDebugView))]
    [DebuggerDisplay("{Value.ToString(),nq}", Name = "{Type.ToString(),nq}", Type = "{Value.GetType().ToString(),nq}")]
    internal sealed class FeatureItem(Type type, object value)
    {
        public Type Type { get; } = type;

        public object Value { get; } = value;
    }

    sealed class FeatureItemDebugView(FeatureItem view)
    {
        [DebuggerDisplay("{Value}", Name = "{Name,nq}", Type = "{Type.ToString(),nq}")]
        internal readonly struct Member(string name, object? value, Type type)
        {
            public string Name { get; } = name;

            public object? Value { get; } = value;

            public Type Type { get; } = type;
        }

        [DebuggerBrowsable(DebuggerBrowsableState.Never)]
        readonly object target = view.Value;

        [DebuggerBrowsable(DebuggerBrowsableState.Never)]
        readonly Type type = view.Type;

        [DebuggerBrowsable(DebuggerBrowsableState.RootHidden)]
        internal Member[] Items => field ??= BuildMemberList().ToArray();

        [UnconditionalSuppressMessage("ReflectionAnalysis", "IL2080", Justification = "This is only required for debug views")]
        List<Member> BuildMemberList()
        {
            var list = new List<Member>();

            if (target == null)
            {
                return list;
            }

            var flags = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;

            foreach (var field in type.GetFields(flags))
            {
                object? value;
                try
                {
                    value = field.GetValue(target);
                }
                catch (Exception ex)
                {
                    value = ex;
                }

                list.Add(new(field.Name, value, field.FieldType));
            }

            foreach (var prop in type.GetProperties(flags))
            {
                object? value;
                try
                {
                    value = prop.GetValue(target, null);
                }
                catch (Exception ex)
                {
                    value = ex;
                }

                list.Add(new(prop.Name, value, prop.PropertyType));
            }

            return list;
        }
    }
}
