// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace OfficeOpenXml;

/// <summary>
/// Represents the base class for composite elements.
/// </summary>
public abstract class OpenXmlCompositeElement : OpenXmlElement
{
    private protected const string UseGenericVersion = "Should use the generic version of this. This overload will be removed in a future version.";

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
        ArgumentNullException.ThrowIfNull(childrenElements);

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
        ArgumentNullException.ThrowIfNull(childrenElements);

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
            // Most elements with text have one child that has it, such as a run with its text. That child's text is
            // returned as it is, where it used to be copied through a StringBuilder.
            var first = FirstChild;

            if (first is null)
            {
                return string.Empty;
            }

            if (first.NextSibling() is null)
            {
                return first.InnerText;
            }

            var innerText = new StringBuilder();

            for (var child = first; child is not null; child = child.NextSibling())
            {
                innerText.Append(child.InnerText);
            }

            return innerText.ToString();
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
                using (var w = new StringWriter(CultureInfo.InvariantCulture))
                {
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
                    var next = default(OpenXmlElement);

                    // then move all children to this element.
                    while (child is not null)
                    {
                        next = child.NextSibling();

                        child = newElement.RemoveChild(child);

                        AppendChild(child);

                        child = next;
                    }
                }
            }
        }
    }

    #endregion

    #region change children

    /// <summary>
    /// Adds the specified element to the element if it is a known child. This adds the element in the correct location according to the schema.
    /// </summary>
    /// <param name="newChild">The OpenXmlElement element to append.</param>
    /// <param name="throwOnError">A flag to indicate if the method should throw if the child could not be added.</param>
    /// <returns>Success if the element was added, otherwise <c>false</c>.</returns>
    public bool AddChild(OpenXmlElement newChild, bool throwOnError = true)
    {
        if (newChild is null)
        {
            if (throwOnError)
            {
                throw new ArgumentNullException(nameof(newChild));
            }

            return false;
        }

        var wasAdded = Metadata.Particle.Set(this, newChild);

        if (throwOnError && !wasAdded)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        return wasAdded;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull("newChild")]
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

        ElementInsertingEvent(newChild);

        var prevNode = LastChild;
        var nextNode = newChild;

        if (prevNode is null)
        {
            nextNode.Next = nextNode;
            lastChild = nextNode;
        }
        else
        {
            nextNode.Next = prevNode.Next;
            prevNode.Next = nextNode;
            lastChild = nextNode;
        }

        ClearChildIndex();
        newChild.Parent = this;
        MarkChanged();

        ElementInsertedEvent(newChild);

        return newChild;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull("newChild")]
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

        ElementInsertingEvent(newChild);

        var nextNode = newChild;
        var prevNode = referenceChild;

        if (prevNode == lastChild)
        {
            nextNode.Next = prevNode.Next;
            prevNode.Next = nextNode;
            lastChild = nextNode;
        }
        else
        {
            var next = prevNode.Next;
            nextNode.Next = next;
            prevNode.Next = nextNode;
        }

        ClearChildIndex();
        newChild.Parent = this;
        MarkChanged();

        ElementInsertedEvent(newChild);

        return newChild;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull("newChild")]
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

        ElementInsertingEvent(newChild);

        var prevNode = newChild;
        var nextNode = referenceChild;

        if (nextNode == FirstChild)
        {
            if (lastChild is null)
            {
                throw new InvalidOperationException();
            }

            prevNode.Next = nextNode;
            lastChild.Next = prevNode;
        }
        else
        {
            var previousSibling = nextNode.PreviousSibling();

            if (previousSibling is null)
            {
                throw new InvalidOperationException();
            }

            prevNode.Next = nextNode;
            previousSibling.Next = prevNode;
        }

        ClearChildIndex();
        newChild.Parent = this;
        MarkChanged();

        ElementInsertedEvent(newChild);

        return newChild;
    }

    /// <inheritdoc/>
    [return: NotNullIfNotNull("newChild")]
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

        if (ChildIndex is { } children)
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
    [return: NotNullIfNotNull("newChild")]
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
    [return: NotNullIfNotNull("newChild")]
    public override T? RemoveChild<T>(T? oldChild)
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

        var removedElement = oldChild;
        var last = lastChild;

        ElementRemovingEvent(removedElement);

        if (removedElement == FirstChild)
        {
            if (removedElement == lastChild)
            {
                lastChild = null;
            }
            else
            {
                if (last is null)
                {
                    throw new InvalidOperationException();
                }

                var nextNode = removedElement.Next;
                last.Next = nextNode;
            }
        }
        else if (removedElement == lastChild)
        {
            var prevNode = removedElement.PreviousSibling();

            if (prevNode is null)
            {
                throw new InvalidOperationException();
            }

            var next = removedElement.Next;
            prevNode.Next = next;
            lastChild = prevNode;
        }
        else
        {
            var prevNode = removedElement.PreviousSibling();

            if (prevNode is null)
            {
                throw new InvalidOperationException();
            }

            var next = removedElement.Next;

            prevNode.Next = next;
        }

        removedElement.Next = null;
        removedElement.Parent = null;
        ClearChildIndex();
        MarkChanged();

        ElementRemovedEvent(removedElement);

        return removedElement;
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
    [return: NotNullIfNotNull("oldChild")]
    public override T? ReplaceChild<T>(OpenXmlElement newChild, T? oldChild)
        where T : class
    {
        if (oldChild is null)
        {
            return null;
        }

        ArgumentNullException.ThrowIfNull(newChild);

        if (oldChild.Parent != this)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsNotChild);
        }

        if (newChild.Parent is not null)
        {
            throw new InvalidOperationException(ExceptionMessages.ElementIsPartOfTree);
        }

        var refChild = oldChild.NextSibling();
        RemoveChild(oldChild);
        InsertBefore(newChild, refChild);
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
    public virtual bool IsValidChild(OpenXmlElement element)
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

    internal override bool HasEditedValues()
    {
        if (base.HasEditedValues())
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
            if (child.HasEditedValues())
            {
                return true;
            }
        } while (child != lastChild);

        return false;
    }

    /// <summary>
    /// Fires the ElementInserting event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to insert.</param>
    void ElementInsertingEvent(OpenXmlElement element) => OpenXmlElementContext?.ElementInsertingEvent(element, this);

    /// <summary>
    /// Fires the ElementInserted event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to insert.</param>
    void ElementInsertedEvent(OpenXmlElement element) => OpenXmlElementContext?.ElementInsertedEvent(element, this);

    /// <summary>
    /// Fires the ElementRemoving event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to remove.</param>
    void ElementRemovingEvent(OpenXmlElement element) => OpenXmlElementContext?.ElementRemovingEvent(element, this);

    /// <summary>
    /// Fires the ElementRemoved event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to be removed.</param>
    void ElementRemovedEvent(OpenXmlElement element) => OpenXmlElementContext?.ElementRemovedEvent(element, this);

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
                else if (xmlReader.NodeType == XmlNodeType.EndElement)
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
                if (!(element is OpenXmlMiscNode))
                {
                    // push MC context based on the context of the child element to be loaded
                    mcContextPushed = PushMcContext(xmlReader, context);
                }

                // Process the element according to the MC behavior
                var action = ElementAction.Normal;
                if (context is not null && context.MCSettings.ProcessMode != Packaging.MarkupCompatibilityProcessMode.NoProcess)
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
        var children = ChildIndex ??= CreateChildIndex();

        if ((uint) index >= (uint) children.Length)
        {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        return children[index];
    }

    internal int CountChildren()
    {
        if (ChildIndex is { } children)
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

    void AddANode(OpenXmlElement node)
    {
        ClearChildIndex();
        node.Parent = this;
        if (lastChild is null)
        {
            node.Next = node;
            lastChild = node;
        }
        else
        {
            node.Next = lastChild.Next;
            lastChild.Next = node;
            lastChild = node;
        }
    }
}
