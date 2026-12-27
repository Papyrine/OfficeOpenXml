// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Specialized;

namespace OfficeOpenXml;

/// <summary>
/// Represents the list value attributes (xsd:list).
/// </summary>
[DebuggerDisplay("{InnerText}")]
public class ListValue<T> : OpenXmlSimpleType,
    IEnumerable<T>
    where T : OpenXmlSimpleType, new()
{
    [DebuggerBrowsable(DebuggerBrowsableState.Never)]
    const string listSeparator = " ";

    // An item doesn't know its list, so changing one doesn't tell the list. Once the items were handed out,
    // the list compares them with TextValue to find out.
    ObservableCollection<T>? list;

    /// <summary>
    /// Initializes a new instance of the <see cref="ListValue{T}"/> class.
    /// </summary>
    public ListValue()
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="ListValue{T}"/> class using the supplied list of values.
    /// </summary>
    /// <param name="list">The list of the values.</param>
    public ListValue(IEnumerable<T> list)
    {
        ArgumentNullException.ThrowIfNull(list);

        this.list = [];
        this.list.CollectionChanged += CollectionChanged;

        foreach (var item in list)
        {
            this.list.Add((T) item.Clone());
        }
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="ListValue{T}"/> class by deep copying the supplied <see cref="ListValue{T}"/> class.
    /// </summary>
    /// <param name="list">The source <see cref="ListValue{T}"/> class.</param>
    public ListValue(ListValue<T> list)
        : this(GetItems(list))
    {
    }

    static ObservableCollection<T> GetItems(ListValue<T> list)
    {
        ArgumentNullException.ThrowIfNull(list);

        return list.ParsedItems();
    }

    internal override bool IsValid
    {
        get
        {
            if (HasValue)
            {
                foreach (var itemValue in list!)
                {
                    if (itemValue is { IsValid: false })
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
            if (list is null && !string.IsNullOrEmpty(TextValue))
            {
                Parse();
            }

            return list is {Count: > 0};
        }
    }

    /// <summary>
    /// Gets the values.
    /// </summary>
    public ICollection<T> Items
    {
        get
        {
            var items = ParsedItems();

            // Whoever has the items can change them at any time
            ItemsHandedOut = true;
            return items;
        }
    }

    /// <summary>
    /// Gets the items for code that doesn't keep or change them, so that it doesn't count as handing them out.
    /// </summary>
    ObservableCollection<T> ParsedItems()
    {
        if (list is null)
        {
            Parse();
        }

        return list;
    }

    /// <summary>
    /// Convert the text to meaningful value. Reading the items isn't a change, so this keeps the text and
    /// <see cref="OpenXmlSimpleType.IsAsLoaded"/> as they are.
    /// </summary>
    [MemberNotNull(nameof(list))]
    void Parse()
    {
        var items = new ObservableCollection<T>();

        if (!string.IsNullOrEmpty(TextValue))
        {
            // split the string by white-space characters as the delimiters.
            foreach (var text in TextValue!.Split((char[]) null!, StringSplitOptions.RemoveEmptyEntries))
            {
                items.Add(
                    new()
                    {
                        InnerText = text,
                    });
            }
        }

        // Only what is added or removed from here on is a change
        items.CollectionChanged += CollectionChanged;
        list = items;
    }

    /// <summary>
    /// Gets or sets the inner XML text.
    /// </summary>
    public override string? InnerText
    {
        get
        {
            if (list is not null)
            {
                if (TextValue is null)
                {
                    WriteText();
                }
                else if (ItemsHandedOut && !TextMatchesItems(TextValue, list))
                {
                    // An item was changed after the text was read or written. Writing the text makes it match
                    // the items again, so this is the last time that the change can be seen.
                    IsAsLoaded = false;
                    WriteText();
                }
            }

            return TextValue;
        }

        set
        {
            TextValue = value;
            list = null;
            ItemsHandedOut = false;
            IsAsLoaded = false;
        }
    }

    void WriteText()
    {
        var textString = new StringBuilder();
        var separator = string.Empty;

        foreach (var value in list!)
        {
            // Null isn't allowed by the annotations, but nothing stops it from being added
            // ReSharper disable once ConditionIsAlwaysTrueOrFalseAccordingToNullableAPIContract
            if (value is not null)
            {
                textString.Append(separator);
                textString.Append(value.ToString());
                separator = listSeparator;
            }
        }

        TextValue = textString.ToString();
    }

    private protected override bool ItemsAreAsLoaded() =>
        list is null ||
        (TextValue is not null && TextMatchesItems(TextValue, list));

    /// <summary>
    /// Gets whether the items still have the texts that they were read from, or that was written for them.
    /// It splits the text as <see cref="Parse"/> does, but without allocating.
    /// </summary>
    static bool TextMatchesItems(string text, ObservableCollection<T> items)
    {
        var position = 0;

        // Not a foreach, because that allocates an enumerator for an ObservableCollection
        // ReSharper disable once ForCanBeConvertedToForeach
        for (var i = 0; i < items.Count; i++)
        {
            var item = items[i];

            // WriteText leaves these out
            // ReSharper disable once ConditionIsAlwaysTrueOrFalseAccordingToNullableAPIContract
            if (item is null)
            {
                continue;
            }

            while (position < text.Length && char.IsWhiteSpace(text[position]))
            {
                position++;
            }

            var start = position;

            while (position < text.Length && !char.IsWhiteSpace(text[position]))
            {
                position++;
            }

            var length = position - start;
            var itemText = item.InnerText;

            if (itemText is null ||
                itemText.Length != length ||
                string.CompareOrdinal(text, start, itemText, 0, length) != 0)
            {
                return false;
            }
        }

        while (position < text.Length && char.IsWhiteSpace(text[position]))
        {
            position++;
        }

        return position == text.Length;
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
