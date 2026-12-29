// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class ValidationContext
{
    readonly Cancel token;

    public ValidationContext(IOpenXmlNamespaceResolver resolver, FileFormatVersions version = FileFormatVersions.Office2007)
        : this(resolver, new(version), new(version), default)
    {
    }

    public ValidationContext(IOpenXmlNamespaceResolver resolver, ValidationSettings settings, ValidationCache cache, Cancel token)
    {
        this.token = token;

        Cache = cache;
        Settings = settings;
        Errors = [];
        McContext = new(resolver, false);

        Stack = new();
        State = new(this);

        Stack.Push(Errors.Add);
    }

    public ValidationCache Cache { get; }

    public ValidationSettings Settings { get; }

    public List<ValidationErrorInfo> Errors { get; }

    /// <summary>
    /// Gets target file format.
    /// </summary>
    public FileFormatVersions FileFormat => Settings.FileFormat;

    public bool Valid => Errors.Count == 0;

    /// <summary>
    /// If a <see cref="CancellationToken"/> is used and is canceled, this will throw. Otherwise, it will
    /// check the number of errors against the <see cref="MaxNumberOfErrors"/>.
    /// </summary>
    /// <returns><c>true</c> if error count is too high.</returns>
    public bool CheckIfCancelled()
    {
        token.ThrowIfCancellationRequested();

        return MaxNumberOfErrors > 0 && Errors.Count >= MaxNumberOfErrors;
    }

    public void Clear() => Errors.Clear();

    public StateManager State { get; }

    /// <summary>
    /// Gets the parts that constraints refer to, by where their path starts and the path. The value is null when there is
    /// no such part.
    /// </summary>
    internal Dictionary<(OpenXmlPartContainer Start, string Path), OpenXmlPart?> ReferencedParts => field ??= [];

    /// <summary>
    /// Gets used to track MC context.
    /// </summary>
    internal MCContext McContext { get; }

    /// <summary>
    /// Gets or sets a value indicating whether collect ExpectedChildren or not.
    /// </summary>
    internal bool CollectExpectedChildren { get; set; }

    /// <summary>
    /// Get the first child of this.Element according to the MC Mode.
    /// </summary>
    /// <returns>The first child in the MC mode.</returns>
    internal OpenXmlElement? GetFirstChildMc()
        => Stack.Current?.Element?.GetFirstChildMc(McContext, FileFormat);

    /// <summary>
    /// Get the next child of this.Element according to the MC Mode.
    /// </summary>
    /// <param name="child">The child after which the next child going to be retrieved.</param>
    /// <returns>The next child after the specified child in the MC mode.</returns>
    internal OpenXmlElement? GetNextChildMc(OpenXmlElement? child)
        => child is null ? null : Stack.Current?.Element?.GetNextChildMc(child, McContext, FileFormat);

    /// <summary>
    /// Gets the maximum number of errors. A zero (0) value means no limitation.
    /// When the errors >= MaxNumberOfErrors, errors will not be recorded, and MaxNumberOfErrorsEvent will be fired.
    /// </summary>
    public int MaxNumberOfErrors => Settings.MaxNumberOfErrors;

    public ValidationStack Stack { get; }

    public ParticleConstraint? GetParticleConstraint() => Stack.Current?.Element is OpenXmlElement element ? Cache.GetConstraint(element) : null;

    public void AddError(ValidationErrorInfo error)
    {
        if (!CheckIfCancelled())
        {
            Stack.Current?.AddError?.Invoke(error);
        }
    }

    public void CreateError(string id, ValidationErrorType errorType, string? description = null)
    {
        var current = Stack.Current;

        var error = new ValidationErrorInfo
        {
            Id = id,
            Description = description ?? string.Empty,
            Part = current?.Part,
            ErrorType = errorType,
            Node = current?.Element,
        };

        AddError(error);
    }

    internal ValidationErrorInfo ComposeSchemaValidationError(OpenXmlElement? element, OpenXmlElement? child, string messageId, params object?[] args)
        => ComposeValidationError(ValidationErrorType.Schema, element, child, messageId, args);

    internal ValidationErrorInfo ComposeMcValidationError(OpenXmlElement? element, string messageId, params object?[] args)
        => ComposeValidationError(ValidationErrorType.MarkupCompatibility, element, null, messageId, args);

    ValidationErrorInfo ComposeValidationError(ValidationErrorType errorType, OpenXmlElement? element, OpenXmlElement? child, string messageId, object?[] args)
    {
        var message = ValidationResources.ResourceManager.GetString(messageId, CultureInfo.CurrentCulture);

        var description = message switch
        {
            null => SR.Format(ExceptionMessages.UnknownError, messageId),
            _ => SR.Format(message, args),
        };

        return new()
        {
            ErrorType = errorType,
            Part = Stack.Current?.Part,
            Node = element,
            Id = messageId,
            RelatedNode = child,
            Description = description,
        };
    }
}
