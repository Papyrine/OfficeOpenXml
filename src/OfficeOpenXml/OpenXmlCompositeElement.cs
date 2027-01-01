// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents the base class for composite elements.
/// </summary>
public abstract class OpenXmlCompositeElement : OpenXmlElement
{
    OpenXmlElement? lastChild;

    /// <summary>
    /// Initializes a new instance of the OpenXmlCompositeElement class.
    /// </summary>
    protected OpenXmlCompositeElement()
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlCompositeElement class using the supplied outer XML.
    /// </summary>
    /// <param name="outerXml">The outer XML of the element.</param>
    protected OpenXmlCompositeElement(string outerXml)
        : base(outerXml)
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlCompositeElement class using the supplied collection of OpenXmlElement elements.
    /// </summary>
    /// <param name="childrenElements">A collection of OpenXmlElement elements.</param>
    protected OpenXmlCompositeElement(IEnumerable<OpenXmlElement> childrenElements)
        : this()
    {
        foreach (var child in childrenElements)
        {
            AppendChild(child);
        }
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlCompositeElement using the supplied array of OpenXmlElement elements.
    /// </summary>
    /// <param name="childrenElements">An array of OpenXmlElement elements.</param>
    protected OpenXmlCompositeElement(params OpenXmlElement[] childrenElements)
        : this()
    {
        foreach (var child in childrenElements)
        {
            AppendChild(child);
        }
    }

    #region public properties

    /// <summary>
    /// Gets the first child of the current OpenXmlElement element.
    /// </summary>
    /// <remarks>
    /// Returns null (Nothing in Visual Basic) if there is no such OpenXmlElement element.
    /// </remarks>
    public override OpenXmlElement? FirstChild
    {
        get
        {
            MakeSureParsed();

            var lastChild = this.lastChild;

            if (lastChild is not null)
            {
                return lastChild.Next;
            }

            return null;
        }
    }

    /// <summary>
    /// Gets the last child of the current OpenXmlElement element.
    /// Returns null (Nothing in Visual Basic) if there is no such OpenXmlElement element.
    /// </summary>
    public override OpenXmlElement? LastChild
    {
        get
        {
            MakeSureParsed();

            return lastChild;
        }
    }

    /// <inheritdoc/>
    public override bool HasChildren => LastChild is not null;

    /// <inheritdoc/>
    public override string InnerText
    {
        get
        {
            var text = new TextCollector();
            CollectInnerText(ref text);
            return text.ToString();
        }
    }

    internal override void CollectInnerText(ref TextCollector text)
    {
        for (var child = FirstChild; child is not null; child = child.NextSibling())
        {
            child.CollectInnerText(ref text);
        }
    }

    /// <inheritdoc/>
    public override string InnerXml
    {
        set
        {
            // first, clear all children
            RemoveAllChildren();

            if (!string.IsNullOrEmpty(value))
            {
                // create an outer XML by wrapping the InnerXml with this element.
                // because XmlReader can not be created on InnerXml ( InnerXml may have several root elements ).
                using var w = new StringWriter(CultureInfo.InvariantCulture);
                using (var writer2 = new XmlDOMTextWriter(w))
                {
                    writer2.WriteStartElement(Prefix, LocalName, NamespaceUri);
                    writer2.WriteRaw(value);
                    writer2.WriteEndElement();
                }

                // create a temp element to parse the xml.
                var newElement = CloneNode(false);
                newElement.OuterXml = w.ToString();

                var child = newElement.FirstChild;

                // then move all children to this element.
                while (child is not null)
                {
                    var next = child.NextSibling();

                    child = newElement.RemoveChild(child);

                    AppendChild(child);

                    child = next;
                }
            }
        }
    }

    #endregion

    #region change children

    /// <summary>
    /// Adds the specified element to the element if it is a known child. This adds the element in the correct location according to the schema.
    /// </summary>
    /// <remarks>
    /// When the schema only allows one element of its type, or one of several elements, the new one replaces the one that
    /// is there. Elements that can occur many times are kept.
    /// </remarks>
    /// <param name="newChild">The OpenXmlElement element to append.</param>
    /// <param name="throwOnError">A flag to indicate if the method should throw if the child could not be added.</param>
    /// <returns>Success if the element was added, otherwise <c>false</c>.</returns>
    public bool AddChild(OpenXmlElement? newChild, bool throwOnError = true)
    {
        if (newChild is null)
        {
            if (throwOnError)
            {
                throw new ArgumentNullException(nameof(newChild));
            }

            return false;
        }

        var wasAdded = Metadata.Particle.Add(this, newChild);

        if (throwOnError && !wasAdded)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        return wasAdded;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(newChild))]
    public override T? AppendChild<T>(T? newChild)
        where T : class
    {
        if (newChild is null)
        {
            return null;
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        var root = ElementInsertingEvent(newChild);

        var prevNode = LastChild;

        if (prevNode is null)
        {
            newChild.Next = newChild;
        }
        else
        {
            newChild.Next = prevNode.Next;
            prevNode.Next = newChild;
        }

        lastChild = newChild;

        ElementInserted(newChild, root);

        return newChild;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(newChild))]
    public override T? InsertAfter<T>(T? newChild, OpenXmlElement? referenceChild)
        where T : class
    {
        if (newChild is null)
        {
            return null;
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        if (referenceChild is null)
        {
            return PrependChild(newChild);
        }

        if (referenceChild.Parent != this)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        var root = ElementInsertingEvent(newChild);

        if (referenceChild == lastChild)
        {
            newChild.Next = referenceChild.Next;
            referenceChild.Next = newChild;
            lastChild = newChild;
        }
        else
        {
            var next = referenceChild.Next;
            newChild.Next = next;
            referenceChild.Next = newChild;
        }

        ElementInserted(newChild, root);

        return newChild;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(newChild))]
    public override T? InsertBefore<T>(T? newChild, OpenXmlElement? referenceChild)
        where T : class
    {
        if (newChild is null)
        {
            return null;
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        if (referenceChild is null)
        {
            return AppendChild(newChild);
        }

        if (referenceChild.Parent != this)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        var root = ElementInsertingEvent(newChild);

        var previous = GetChildBefore(referenceChild);
        newChild.Next = referenceChild;
        previous.Next = newChild;

        ElementInserted(newChild, root);

        return newChild;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(newChild))]
    public override T? InsertAt<T>(T? newChild, int index)
        where T : class
    {
        if (newChild is null)
        {
            return null;
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        ArgumentOutOfRangeException.ThrowIfNegative(index);

        if (index == 0)
        {
            return PrependChild(newChild);
        }

        // Doesn't create the array of children, because inserting discards it
        OpenXmlElement? referenceChild;

        if (ChildLookup?.Children is { } children)
        {
            ArgumentOutOfRangeException.ThrowIfGreaterThan(index, children.Length);

            referenceChild = index == children.Length ? null : children[index];
        }
        else
        {
            referenceChild = FirstChild;

            for (var i = 0; i < index; i++)
            {
                if (referenceChild is null)
                {
                    throw new ArgumentOutOfRangeException(nameof(index));
                }

                referenceChild = referenceChild.NextSibling();
            }
        }

        return referenceChild is null ? AppendChild(newChild) : InsertBefore(newChild, referenceChild);
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(newChild))]
    public override T? PrependChild<T>(T? newChild)
        where T : class
    {
        if (newChild is null)
        {
            return null;
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        return InsertBefore(newChild, FirstChild);
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(oldChild))]
    public override T? RemoveChild<T>(T? oldChild)
        where T : class
    {
        if (oldChild is null)
        {
            return null;
        }

        RemoveChild(oldChild, null);

        return oldChild;
    }

    // Finding the child before the one to remove means reading the children from the first. So a caller that removes
    // several and already knows it passes it in.
    internal void RemoveChild(OpenXmlElement oldChild, OpenXmlElement? previous)
    {
        if (oldChild.Parent != this)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        var root = ElementRemovingEvent(oldChild);

        // What handled the event can have changed the children, so the one passed in is checked
        if (previous?.Parent != this || previous.Next != oldChild)
        {
            previous = GetChildBefore(oldChild);
        }

        if (previous == oldChild)
        {
            // The only one
            lastChild = null;
        }
        else
        {
            previous.Next = oldChild.Next;

            if (oldChild == lastChild)
            {
                lastChild = previous;
            }
        }

        oldChild.Next = null;
        oldChild.Parent = null;
        ChildLookup?.Removed(oldChild, previous);

        if (root is not null)
        {
            root.IsAsLoaded = false;
            root.ExistingContext?.ElementRemovedEvent(oldChild, this);
        }
    }

    /// <summary>
    /// Removes all of the current element's child elements.
    /// </summary>
    public override void RemoveAllChildren()
    {
        var element = FirstChild;
        while (element is not null)
        {
            var next = element.NextSibling();

            RemoveChild(element);

            element = next;
        }

        Debug.Assert(lastChild is null);
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull(nameof(oldChild))]
    public override T? ReplaceChild<T>(OpenXmlElement newChild, T? oldChild)
        where T : class
    {
        if (oldChild is null)
        {
            return null;
        }

        if (oldChild.Parent != this)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        // Found once for both. Inserting after null makes the new one the first.
        var previous = oldChild.PreviousSibling();
        RemoveChild(oldChild, previous);
        InsertAfter(newChild, previous);
        return oldChild;
    }

    #endregion

    /// <summary>
    /// Determines whether the specified <see cref="OpenXmlElement"/> is a valid child element
    /// for this <see cref="OpenXmlCompositeElement"/> according to the schema definition.
    /// </summary>
    /// <param name="element">The <see cref="OpenXmlElement"/> to validate as a child.</param>
    /// <returns>
    /// <c>true</c> if the specified element is a valid child; otherwise, <c>false</c>.
    /// </returns>
    public virtual bool IsValidChild(OpenXmlElement? element)
    {
        if (element is null)
        {
            return false;
        }

        foreach (var elem in Metadata.Children.Elements)
        {
            if (elem.Type.Name.Equals(element.Metadata.Type.Name))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Saves all of the current node's children to the specified XmlWriter.
    /// </summary>
    /// <param name="w">The XmlWriter at which to save the child nodes. </param>
    internal override void WriteContentTo(XmlWriter w)
    {
        if (HasChildren)
        {
            foreach (var childElement in ChildElements)
            {
                childElement.WriteTo(w);
            }
        }
    }

    internal override bool HasEditedValues(int save)
    {
        if (base.HasEditedValues(save))
        {
            return true;
        }

        if (lastChild is null)
        {
            return false;
        }

        var child = lastChild;
        do
        {
            child = child.Next!;
            if (child.HasEditedValues(save))
            {
                return true;
            }
        } while (child != lastChild);

        return false;
    }

    // Every change needs the root element, for its two events and because it has to know that it was changed. So it is
    // looked for once, and again only after something handled the first event, which can have moved this element.

    /// <summary>
    /// Fires the ElementInserting event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to insert.</param>
    /// <returns>The root element of the part, if there is one.</returns>
    OpenXmlPartRootElement? ElementInsertingEvent(OpenXmlElement element)
    {
        var root = GetPartRoot();

        return root?.ExistingContext?.ElementInsertingEvent(element, this) == true
            ? GetPartRoot()
            : root;
    }

    /// <summary>
    /// Finishes an insertion and fires the ElementInserted event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element that is in the list of children now.</param>
    /// <param name="root">The root element of the part, if there is one.</param>
    void ElementInserted(OpenXmlElement element, OpenXmlPartRootElement? root)
    {
        ChildLookup?.Clear();
        element.Parent = this;

        if (root is not null)
        {
            root.IsAsLoaded = false;
            root.ExistingContext?.ElementInsertedEvent(element, this);
        }
    }

    /// <summary>
    /// Fires the ElementRemoving event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to remove.</param>
    /// <returns>The root element of the part, if there is one.</returns>
    OpenXmlPartRootElement? ElementRemovingEvent(OpenXmlElement element)
    {
        var root = GetPartRoot();

        return root?.ExistingContext?.ElementRemovingEvent(element, this) == true
            ? GetPartRoot()
            : root;
    }

    /// <summary>
    /// Populates the XML into a strong typed DOM tree.
    /// </summary>
    /// <param name="xmlReader">The XmlReader to read the XML content.</param>
    /// <param name="loadMode">Specifies a load mode that is either lazy or full.</param>
    /// <param name="context">The context of what is being loaded.</param>
    private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context)
    {
        LoadAttributes(xmlReader, context);

        if (!xmlReader.IsEmptyElement)
        {
            xmlReader.Read(); // read this element

            while (!xmlReader.EOF)
            {
                // O15:#3024890, OpenXmlCompositeElement ignores the Whitespace NodeType.
                if (xmlReader.NodeType == XmlNodeType.Whitespace)
                {
                    xmlReader.Skip();
                    continue;
                }

                if (xmlReader.NodeType == XmlNodeType.EndElement)
                {
                    Debug.Assert(string.Equals(xmlReader.LocalName, LocalName, StringComparison.Ordinal));
                    xmlReader.Skip(); // move to next node
                    break;
                }

                var element = ElementFactory(xmlReader);

                // set parent before Load( ) call. AlternateContentChoice need parent info on loading.
                element.Parent = this;

                // After it has its parent, because finding the metadata from the element has to give the same
                if (context is not null)
                {
                    element.SeedMetadata(context.MetadataFactory);
                }

                var isACB = element is AlternateContent;
                if (isACB && context is not null)
                {
                    context.ACBlockLevel++;
                }

                var mcContextPushed = false;
                if (element is not OpenXmlMiscNode)
                {
                    // push MC context based on the context of the child element to be loaded
                    mcContextPushed = PushMcContext(xmlReader, context);
                }

                // Process the element according to the MC behavior
                var action = ElementAction.Normal;
                if (context is { MCSettings.ProcessMode: not MarkupCompatibilityProcessMode.NoProcess })
                {
                    action = context.MCContext.GetElementAction(element, context.MCSettings.TargetFileFormatVersions);
                }

                element.Load(xmlReader, loadMode, context);

                if (mcContextPushed)
                {
                    PopMcContext(context);
                }

                if (isACB && context is not null)
                {
                    context.ACBlockLevel--;
                }

                switch (action)
                {
                    case ElementAction.Normal:
                    {
                        AddANode(element);
                        break;
                    }

                    case ElementAction.Ignore:
                    {
                        element.Parent = null;
                        continue;
                    }

                    case ElementAction.ProcessContent:
                    {
                        element.Parent = null;
                        while (element.ChildElements.Count > 0)
                        {
                            if (element.FirstChild is not OpenXmlElement node)
                            {
                                break;
                            }

                            node.Remove();
                            var newnode = default(OpenXmlElement);

                            // If node is an UnknowElement, we should try to see whether the parent element can load the node as strong typed element
                            if (node is OpenXmlUnknownElement)
                            {
                                newnode = CreateElement(new(node.NamespaceUri, node.LocalName), node.Prefix);

                                if (newnode is not OpenXmlUnknownElement)
                                {
                                    // The following method will load the element in MCMode.Full
                                    // since the node is already MC-processed when loading as unknown type, full loading the outerXml is fine
                                    newnode.OuterXml = node.OuterXml;

                                    // unnecessary xmlns attribute will be added, remove it.
                                    RemoveUnnecessaryExtAttr(node, newnode);
                                }
                                else
                                {
                                    newnode = null;
                                }
                            }

                            if (newnode is not null)
                            {
                                AddANode(newnode);
                            }
                            else
                            {
                                // append the original node
                                AddANode(node);
                            }
                        }

                        break;
                    }

                    case ElementAction.ACBlock:
                    {
                        if (element is not AlternateContent acb)
                        {
                            break;
                        }

                        // The action can only be this one when there is a context
                        var effectiveNode = context!.MCContext.GetContentFromACBlock(acb, context.MCSettings.TargetFileFormatVersions);
                        if (effectiveNode is null)
                        {
                            break;
                        }

                        element.Parent = null;
                        effectiveNode.Parent = null;
                        while (effectiveNode.FirstChild is not null)
                        {
                            var node = effectiveNode.FirstChild;
                            node.Remove();
                            AddANode(node);
                            node.CheckMustUnderstandAttr(context);
                        }

                        break;
                    }
                }
            }
        }
        else
        {
            xmlReader.Skip();
        }

        // Set raw outer xml to empty to indicate that it passed
        RawOuterXml = string.Empty;
    }

    static void RemoveUnnecessaryExtAttr(OpenXmlElement node, OpenXmlElement newnode)
    {
        // Reconstruct the nsMappings for the new node based on the original node
        node.MakeSureParsed();
        if (newnode.NamespaceDeclField is not null && node.NamespaceDeclField is not null)
        {
            newnode.NamespaceDeclField = [.. node.NamespaceDeclField];
        }
    }

    private protected OpenXmlElement? GetElement(in OpenXmlSchemaType type)
        => Metadata.Particle.Get(this, type);

    private protected bool SetElement(OpenXmlElement? value, OpenXmlSchemaType type)
        => Metadata.Particle.Set(this, value, type);

    /// <summary>
    /// Gets the child at an index from an array of the children. The array is kept until the children change, so that
    /// reading many of them by index doesn't walk the list for each one.
    /// </summary>
    internal OpenXmlElement GetChildAt(int index)
    {
        var children = GetOrAddChildLookup().Children ??= CreateChildIndex();

        if ((uint) index >= (uint) children.Length)
        {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        return children[index];
    }

    internal int CountChildren()
    {
        if (ChildLookup?.Children is { } children)
        {
            return children.Length;
        }

        var count = 0;

        for (var element = FirstChild; element is not null; element = element.NextSibling())
        {
            count++;
        }

        return count;
    }

    /// <summary>
    /// Gets the child before one of the children, which is the last one for the first. A child only knows the one after
    /// it, so this has to search. It continues where the last search ended, so going through many children takes about
    /// as long as reading them once, and not once for each.
    /// </summary>
    internal OpenXmlElement GetChildBefore(OpenXmlElement child)
    {
        var last = LastChild ?? throw new InvalidOperationException();

        if (last.Next == child)
        {
            return last;
        }

        var lookup = ChildLookup;

        if (lookup is not null && lookup.TryGetBefore(child, out var found))
        {
            return found;
        }

        var start = lookup?.Near is { } near && near.Parent == this ? near : last;
        var current = start;
        var steps = 0;

        while (current.Next != child)
        {
            current = current.Next!;
            steps++;

            if (current == start)
            {
                throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
            }
        }

        // Most elements have few children, and don't need it
        if (steps > ChildLookup.LongSearch)
        {
            lookup ??= GetOrAddChildLookup();
            lookup.Near = current;

            // Going backwards, the next child is always the one that is furthest from here. An array has both
            // directions, but changing the children discards it, so it is only worth it when they stay the same.
            if (lookup.WasSearched)
            {
                lookup.Children = CreateChildIndex();
            }

            lookup.WasSearched = true;
        }

        return current;
    }

    OpenXmlElement[] CreateChildIndex()
    {
        // Parses the element if that is still to do
        var last = LastChild;

        if (last is null)
        {
            return [];
        }

        var count = 1;

        for (var element = last.Next!; element != last; element = element.Next!)
        {
            count++;
        }

        var children = new OpenXmlElement[count];
        var current = last;

        for (var i = 0; i < children.Length; i++)
        {
            current = current.Next!;
            children[i] = current;
        }

        return children;
    }

    // Adds a child without telling anything about it, so only for elements that are being created or loaded
    internal void AddANode(OpenXmlElement node)
    {
        ChildLookup?.Clear();
        node.Parent = this;
        if (lastChild is null)
        {
            node.Next = node;
        }
        else
        {
            node.Next = lastChild.Next;
            lastChild.Next = node;
        }

        lastChild = node;
    }
}
