// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.ObjectModel;

namespace OfficeOpenXml;

/// <summary>
/// Represents the Open XML document reader class.
/// </summary>
public class OpenXmlDomReader : OpenXmlReader
{
    readonly Stack<OpenXmlElement> elementStack;

    OpenXmlElement rootElement;
    ElementState elementState;

    /// <summary>
    /// Initializes a new instance of the OpenXmlDomReader class.
    /// </summary>
    /// <param name="openXmlElement">The OpenXmlElement to read.</param>
    public OpenXmlDomReader(OpenXmlElement openXmlElement)
        : base()
    {
        ArgumentNullException.ThrowIfNull(openXmlElement);

        rootElement = openXmlElement;
        elementState = ElementState.Null;

        elementStack = new();
        elementState = ElementState.Null;
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlDomReader class using the supplied OpenXmlElement and Boolean values.
    /// </summary>
    /// <param name="openXmlElement">The OpenXmlElement to read.</param>
    /// <param name="readMiscNodes">Specify false to indicate to the reader to skip all miscellaneous nodes. The default value is false.</param>
    public OpenXmlDomReader(OpenXmlElement openXmlElement, bool readMiscNodes)
        : base(readMiscNodes)
    {
        ArgumentNullException.ThrowIfNull(openXmlElement);

        rootElement = openXmlElement;
        elementState = ElementState.Null;

        elementStack = new();
        elementState = ElementState.Null;
    }

    /// <summary>
    /// Gets the list of attributes of the current element.
    /// </summary>
    public override ReadOnlyCollection<OpenXmlAttribute> Attributes
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (elementState == ElementState.Start)
            {
                Debug.Assert(elementStack.Count > 0);

                var element = elementStack.Peek();

                return new(element.GetAttributes());
            }
            else
            {
                return NoAttributes;
            }
        }
    }

    /// <summary>
    /// Gets the namespace declarations of the current element.
    /// </summary>
    public override IEnumerable<KeyValuePair<string, string>> NamespaceDeclarations
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (elementState == ElementState.Start)
            {
                Debug.Assert(elementStack.Count > 0);

                var element = elementStack.Peek();

                return element.NamespaceDeclarations;
            }
            else
            {
                return [];
            }
        }
    }

    /// <summary>
    /// Gets the type of the corresponding strong typed class of the current element.
    /// </summary>
    public override Type ElementType
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();
            return elementStack.Peek().GetType();
        }
    }

    /// <inheritdoc/>
    public override bool IsMiscNode
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (elementState == ElementState.MiscNode)
            {
                Debug.Assert(ElementType == typeof(OpenXmlMiscNode));
                return true;
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override bool IsStartElement
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (!IsMiscNode)
            {
                if (elementState == ElementState.Start || elementState == ElementState.LeafStart)
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override bool IsEndElement
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (!IsMiscNode)
            {
                if (elementState == ElementState.End)
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override int Depth
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            Debug.Assert(elementStack.Count > 0);
            return elementStack.Count - 1;  // depth of root element is 0
        }
    }

    /// <inheritdoc/>
    public override bool EOF
    {
        get
        {
            ThrowIfObjectDisposed();

            return elementState == ElementState.EOF;
        }
    }

    /// <inheritdoc/>
    public override string LocalName
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();
            return elementStack.Peek().LocalName;
        }
    }

    /// <inheritdoc/>
    public override string NamespaceUri
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();
            return elementStack.Peek().NamespaceUri;
        }
    }

    /// <inheritdoc/>
    public override string Prefix
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();
            return elementStack.Peek().Prefix;
        }
    }

    /// <inheritdoc/>
    public override bool Read()
    {
        ThrowIfObjectDisposed();
        var result = MoveToNextElement();

        if (result && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (result && IsMiscNode)
            {
                result = MoveToNextElement();
            }
        }

        return result;
    }

    /// <inheritdoc/>
    public override bool ReadFirstChild()
    {
        ThrowIfObjectDisposed();
        var result = MoveToFirstChild();

        if (result && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (result && IsMiscNode)
            {
                result = MoveToNextSibling();
            }
        }

        return result;
    }

    /// <inheritdoc/>
    public override bool ReadNextSibling()
    {
        ThrowIfObjectDisposed();
        var result = MoveToNextSibling();

        if (result && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (result && IsMiscNode)
            {
                result = MoveToNextSibling();
            }
        }

        return result;
    }

    /// <inheritdoc/>
    public override void Skip()
    {
        ThrowIfObjectDisposed();
        InnerSkip();

        if (!EOF && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (!EOF && IsMiscNode)
            {
                InnerSkip();
            }
        }
    }

    #region private methods

    /// <summary>
    /// Move to next element
    /// </summary>
    /// <returns>true if the next element was read successfully; false if there are no more elements to read. </returns>
    bool MoveToNextElement()
    {
        if (elementState == ElementState.Null)
        {
            return ReadRoot();
        }

        switch (elementState)
        {
            case ElementState.EOF:
                return false;

            case ElementState.Start:
                {
                    var element = elementStack.Peek();
                    if (element.FirstChild is OpenXmlElement child)
                    {
                        elementStack.Push(child);
                        if (child is OpenXmlMiscNode)
                        {
                            elementState = ElementState.MiscNode;
                        }
                        else
                        {
                            elementState = ElementState.Start;
                        }
                    }
                    else
                    {
                        // at start state
                        elementState = ElementState.End;
                    }
                }

                break;

            case ElementState.End:
            case ElementState.MiscNode:
                {
                    // at end state, find next element
                    var element = elementStack.Pop();

                    if (elementStack.Count > 0)
                    {
                        element = element.NextSibling();
                        if (element is not null)
                        {
                            elementStack.Push(element);

                            if (element is OpenXmlMiscNode)
                            {
                                elementState = ElementState.MiscNode;
                            }
                            else
                            {
                                elementState = ElementState.Start;
                            }
                        }
                        else
                        {
                            elementState = ElementState.End;
                        }
                    }
                    else
                    {
                        Debug.Assert(element == rootElement);

                        // no more elements
                        elementState = ElementState.EOF;
                        return false;
                    }
                }

                break;

            default:
                Debug.Assert(elementState == ElementState.Start ||
                    elementState == ElementState.End ||
                    elementState == ElementState.EOF);
                return false;
        }

        return true;
    }

    /// <summary>
    /// Move to first child
    /// </summary>
    /// <returns>true if the first child element was read successfully; false if there are no child elements to read. </returns>
    /// <remarks>Only can be called on element start. Current will move to the end tag if no child element.</remarks>
    bool MoveToFirstChild()
    {
        ThrowIfNull();

        if (elementState != ElementState.Start)
        {
            return false;
        }

        var element = elementStack.Peek();

        if (element.FirstChild is OpenXmlElement child)
        {
            elementStack.Push(child);
            if (child is OpenXmlMiscNode)
            {
                elementState = ElementState.MiscNode;
            }
            else
            {
                elementState = ElementState.Start;
            }

            return true;
        }
        else
        {
            elementState = ElementState.End;
            return false;
        }
    }

    /// <summary>
    /// Move to  next sibling element
    /// </summary>
    /// <returns>true if the next sibling element was read successfully; false if there are no more sibling elements to read. </returns>
    /// <remarks>Current will move to the end tag of the parent if no more sibling element.</remarks>
    bool MoveToNextSibling()
    {
        if (elementState == ElementState.EOF)
        {
            return false;
        }

        ThrowIfNull();

        if (elementStack.Count == 0)
        {
            elementState = ElementState.EOF;
            return false;
        }

        var element = elementStack.Pop();

        // Fix bug #253890, case: the element used to constructor this DOM reader is not root element ( aka. it has parents and siblings. )
        // the stack is empty means we should move to EOF.
        if (elementStack.Count == 0)
        {
            elementState = ElementState.EOF;
            return false;
        }

        element = element.NextSibling();
        if (element is not null)
        {
            elementStack.Push(element);
            if (element is OpenXmlMiscNode)
            {
                elementState = ElementState.MiscNode;
            }
            else
            {
                elementState = ElementState.Start;
            }

            return true;
        }
        else
        {
            if (elementStack.Count > 0)
            {
                elementState = ElementState.End;
            }
            else
            {
                // no more element, EOF
                elementState = ElementState.EOF;
            }

            return false;
        }
    }

    /// <summary>
    /// Skips the children of the current node.
    /// </summary>
    void InnerSkip()
    {
        switch (elementState)
        {
            case ElementState.Null:
                ThrowIfNull();
                return;

            case ElementState.EOF:
                return;

            case ElementState.End:
            case ElementState.MiscNode:
                MoveToNextElement();
                return;

            case ElementState.Start:
                MoveToNextSibling();
                return;

            default:
                Debug.Assert(elementState == ElementState.Start ||
                    elementState == ElementState.End ||
                    elementState == ElementState.EOF);
                return;
        }
    }

    #endregion

    /// <inheritdoc/>
    public override OpenXmlElement LoadCurrentElement()
    {
        // TODO: should we return a clone?
        // The user expect the element in the tree returned? Is this assumption correct?
        ThrowIfObjectDisposed();
        ThrowIfNull();
        ThrowIfEof();

        if (elementState == ElementState.Start)
        {
            var element = elementStack.Peek();

            elementState = ElementState.End;

            return element;
        }
        else if (elementState == ElementState.MiscNode)
        {
            Debug.Assert(ReadMiscNodes);

            var element = elementStack.Peek();

            Skip();

            return element;
        }
        else
        {
            throw new InvalidOperationException(ExceptionMessages.ReaderInEndState);
        }
    }

    /// <inheritdoc/>
    public override string GetText()
    {
        ThrowIfObjectDisposed();
        if (elementState == ElementState.Start)
        {
            if (elementStack.Peek() is OpenXmlLeafTextElement textElement)
            {
                return textElement.Text;
            }
        }

        return string.Empty;
    }

    /// <inheritdoc/>
    public override void Close()
    {
        ThrowIfObjectDisposed();
        elementState = ElementState.EOF;
        elementStack.Clear();
        rootElement = null!;
    }

    #region private methods

    bool ReadRoot()
    {
        elementStack.Push(rootElement);
        if (rootElement is OpenXmlMiscNode)
        {
            elementState = ElementState.MiscNode;
        }
        else
        {
            elementState = ElementState.Start;
        }

        return true;
    }

    void ThrowIfNull()
    {
        if (elementState == ElementState.Null)
        {
            throw new InvalidOperationException(ExceptionMessages.ReaderInNullState);
        }
    }

    void ThrowIfEof()
    {
        if (elementState == ElementState.EOF || elementStack.Count <= 0)
        {
            throw new InvalidOperationException(ExceptionMessages.ReaderInEofState);
        }
    }

    #endregion
}
