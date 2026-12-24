// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.ObjectModel;
using System.Collections.Specialized;

namespace OfficeOpenXml;

/// <summary>
/// Represents the list value attributes (xsd:list).
/// </summary>
[DebuggerDisplay("{InnerText}")]
public class ListValue<T> : OpenXmlSimpleType, IEnumerable<T>
    where T : OpenXmlSimpleType, new()
{
    [DebuggerBrowsable(DebuggerBrowsableState.Never)]
    const string listSeparator = " ";

    ObservableCollection<T>? list;

    /// <summary>
    /// Initializes a new instance of the <see cref="ListValue{T}"/> class.
    /// </summary>
    public ListValue()
        : base()
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="ListValue{T}"/> class using the supplied list of values.
    /// </summary>
    /// <param name="list">The list of the values.</param>
    public ListValue(IEnumerable<T> list)
        : base()
    {
        ArgumentNullException.ThrowIfNull(list);

        this.list = [];
        this.list.CollectionChanged += CollectionChanged;

        foreach (var item in list)
        {
            this.list.Add((T)item.Clone());
        }
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="ListValue{T}"/> class by deep copying the supplied <see cref="ListValue{T}"/> class.
    /// </summary>
    /// <param name="list">The source <see cref="ListValue{T}"/> class.</param>
    public ListValue(ListValue<T> list)
        : this(list?.Items!)
    {
    }

    internal override bool IsValid
    {
        get
        {
            if (HasValue)
            {
                foreach (var itemValue in this)
                {
                    if (itemValue is not null && !itemValue.IsValid)
                    {
                        return false;
                    }
                }

                return true;
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override bool HasValue
    {
        get
        {
            if (list is null)
            {
                if (!string.IsNullOrEmpty(TextValue))
                {
                    TryParse();
                }
            }

            if (list is null)
            {
                return false;
            }
            else
            {
                return list.Count > 0;
            }
        }
    }

    /// <summary>
    /// Gets the values.
    /// </summary>
    public ICollection<T> Items
    {
        get
        {
            if (list is null)
            {
                if (!string.IsNullOrEmpty(TextValue))
                {
                    Parse();
                }
                else
                {
                    list = [];
                    list.CollectionChanged += CollectionChanged;
                }
            }

            Debug.Assert(list is not null);
            return list!;
        }
    }

    /// <summary>
    /// Convert the text to meaningful value.
    /// </summary>
    void Parse()
    {
        list = [];
        list.CollectionChanged += CollectionChanged;

        if (!string.IsNullOrEmpty(TextValue))
        {
            // split the string by white-space characters as the delimiters.
            var items = TextValue!.Split((char[])null!, StringSplitOptions.RemoveEmptyEntries);

            foreach (var item in items)
            {
                var itemValue = new T
                {
                    InnerText = item,
                };
                list.Add(itemValue);
            }
        }
    }

    /// <summary>
    /// Convert the text to meaningful value.
    /// </summary>
    /// <returns></returns>
    bool TryParse()
    {
        if (!string.IsNullOrEmpty(TextValue))
        {
            // split the string by white-space characters as the delimiters.
            var items = TextValue!.Split((char[])null!, StringSplitOptions.RemoveEmptyEntries);

            var list = new ObservableCollection<T>();

            foreach (var item in items)
            {
                var itemValue = new T
                {
                    InnerText = item,
                };
                list.Add(itemValue);
            }

            this.list = list;
            this.list.CollectionChanged += CollectionChanged;
            return true;
        }

        return false;
    }

    /// <summary>
    /// Gets or sets the inner XML text.
    /// </summary>
    public override string? InnerText
    {
        get
        {
            if (TextValue is null && list is not null)
            {
                var textString = new StringBuilder();
                var separator = string.Empty;

                foreach (var value in list)
                {
                    if (value is not null)
                    {
                        textString.Append(separator);
                        textString.Append(value.ToString());
                        separator = listSeparator;
                    }
                }

                TextValue = textString.ToString();
            }

            return TextValue;
        }

        set
        {
            TextValue = value;
            list = null;
            IsAsLoaded = false;
        }
    }

    private protected override OpenXmlSimpleType CloneImpl() => new ListValue<T>(this);

    void CollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
    {
        // clear the TextValue when the collection is changed.
        TextValue = null;
        IsAsLoaded = false;
    }

    /// <inheritdoc/>
    public IEnumerator<T> GetEnumerator() => Items.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
