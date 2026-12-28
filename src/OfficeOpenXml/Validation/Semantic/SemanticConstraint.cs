// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Base class for each semantic constraint category.
/// </summary>
abstract class SemanticConstraint(SemanticValidationLevel level) : IValidator
{
    public SemanticValidationLevel SemanticValidationLevel { get; } = level;

    public virtual SemanticValidationLevel StateScope => SemanticValidationLevel;

    public ApplicationType Application { get; init; } = ApplicationType.All;

    public FileFormatVersions Version { get; init; } = FileFormatVersions.Office2007;

    protected static bool TryFindAttribute(OpenXmlElement element, OpenXmlQualifiedName attribute, out AttributeCollection.AttributeEntry result)
    {
        result = default;

        foreach (var entry in element.ParsedState.Attributes)
        {
            // Some schematron expressions don't have the right namespace, so we'll allow that if there's no exact match
            if (string.Equals(entry.Property.QName.Name, attribute.Name, StringComparison.Ordinal))
            {
                result = entry;

                if (entry.Property.QName.Namespace.Equals(attribute.Namespace))
                {
                    return true;
                }
            }
        }

        return !result.IsNil;
    }

    /// <summary>
    /// Semantic validation logic
    /// </summary>
    /// <param name="context">return null if validation succeed</param>
    public void Validate(ValidationContext context)
    {
        Get(context, out var level, out var type);

        if ((SemanticValidationLevel & level) == level)
        {
            if (context.FileFormat.AtLeast(Version) && (Application & type) == type)
            {
                var err = ValidateCore(context);

                if (err is not null)
                {
                    context.AddError(err);
                }
            }
        }
    }

    public abstract ValidationErrorInfo? ValidateCore(ValidationContext context);

    static void Get(ValidationContext context, out SemanticValidationLevel level, out ApplicationType type)
    {
        var current = context.Stack.Current;

        if (current is null)
        {
            throw new InvalidOperationException();
        }

        if (current.Package is not null)
        {
            level = SemanticValidationLevel.Package;
            type = current.Package.Features.GetRequired<IApplicationTypeFeature>().Type;
        }
        else if (current.Part is not null)
        {
            level = SemanticValidationLevel.Part;
            type = current.Part.Features.GetRequired<IApplicationTypeFeature>().Type;
        }
        else
        {
            level = SemanticValidationLevel.Element;
            type = ApplicationType.All;
        }
    }

    protected static OpenXmlPart? GetReferencedPart(ValidationContext context, string path)
    {
        var current = context.Stack.Current;

        if (current?.Part is null)
        {
            return null;
        }

        if (path == ".")
        {
            return current.Part;
        }

        if (current.Package is null)
        {
            return null;
        }

        // This is asked for every element with the attribute, such as every styled cell, and there are only a few answers.
        // An absolute path starts at the package, and the others at the part.
        OpenXmlPartContainer start = path is ['/', ..] ? current.Package : current.Part;

        if (!context.ReferencedParts.TryGetValue((start, path), out var part))
        {
            part = FindReferencedPart(current.Package, current.Part, path);
            context.ReferencedParts.Add((start, path), part);
        }

        return part;
    }

    static OpenXmlPart? FindReferencedPart(OpenXmlPackage package, OpenXmlPart current, string path)
    {
        var parts = path.Split('/');

        if (string.IsNullOrEmpty(parts[0]))
        {
            return GetPartThroughPartPath(package.Parts, parts.Skip(1)); // absolute path
        }

        if (parts[0] == "..")
        {
            return package
                .GetAllParts()
                .First(_ => _.Parts.Any(_ => _.OpenXmlPart.PackagePart.Uri == current.PackagePart.Uri));
        }

        return GetPartThroughPartPath(current.Parts, parts); // relative path
    }

    protected static OpenXmlQualifiedName GetAttributeQualifiedName(OpenXmlElement element, byte attributeID) => element.ParsedState.Attributes[attributeID].Property.QName;

    static bool CompareBooleanValue(bool value1, string value2)
    {
        if (bool.TryParse(value2, out var parsedValue))
        {
            return value1 == parsedValue;
        }

        return false;
    }

    protected static bool AttributeValueEquals(OpenXmlSimpleType type, string value, bool ignoreCase)
    {
        if (type is HexBinaryValue hexValue)
        {
            if (!hexValue.HasValue)
            {
                return true;
            }

            return Convert.ToInt64(hexValue.Value, 16) == Convert.ToInt64(value, 16);
        }

        if (type is BooleanValue boolValue)
        {
            if (!boolValue.HasValue)
            {
                return false;
            }

            if (CompareBooleanValue(boolValue.Value, value))
            {
                return true;
            }
        }

        if (type is OnOffValue onOffValue)
        {
            if (!onOffValue.HasValue)
            {
                return false;
            }

            if (CompareBooleanValue(onOffValue.Value, value))
            {
                return true;
            }
        }

        if (type is TrueFalseValue trueFalseValue)
        {
            if (!trueFalseValue.HasValue)
            {
                return false;
            }

            if (CompareBooleanValue(trueFalseValue.Value, value))
            {
                return true;
            }
        }

        if (type is TrueFalseBlankValue trueFalseBlankValue)
        {
            if (!trueFalseBlankValue.HasValue)
            {
                return false;
            }

            if (CompareBooleanValue(trueFalseBlankValue.Value, value))
            {
                return true;
            }
        }

        if (ignoreCase)
        {
            return string.Equals(value, type.InnerText, StringComparison.OrdinalIgnoreCase);
        }

        return string.Equals(value, type.InnerText, StringComparison.Ordinal);
    }

    protected static bool GetAttrNumVal(OpenXmlSimpleType attributeValue, out double value)
    {
        if (attributeValue is HexBinaryValue hexBinaryValue)
        {
            var result = long.TryParse(hexBinaryValue.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var val);
            value = val;
            return result;
        }

        return double.TryParse(attributeValue.InnerText, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
    }

    [SuppressMessage("Performance", "CA1851:Possible multiple enumerations of 'IEnumerable' collection", Justification = "We're resetting the parts variable, but the analyzer doesn't realize that")]
    static OpenXmlPart? GetPartThroughPartPath(IEnumerable<IdPartPair> pairs, IEnumerable<string> path)
    {
        var foundPart = default(OpenXmlPart);
        var parts = pairs;

        foreach (var pathPart in path)
        {
            foundPart = parts
                .Where(_ => _.OpenXmlPart.GetType().Name == pathPart)
                .Select(_ => _.OpenXmlPart)
                .SingleOrDefault();

            if (foundPart is not { })
            {
                return null;
            }

            parts = foundPart.Parts;
        }

        return foundPart;
    }

    protected readonly struct PartHolder<T>(T item, OpenXmlPart? part)
    {
        public T Item { get; } = item;

        public OpenXmlPart? Part { get; } = part;
    }
}
