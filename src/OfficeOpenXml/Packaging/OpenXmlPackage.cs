// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Packaging;

/// <summary>
/// Represents a base class for strong typed Open XML document classes.
/// </summary>
public abstract class OpenXmlPackage : OpenXmlPartContainer, IDisposable
{
    internal static Uri Uri { get; } = new("/", UriKind.Relative);

    bool isDisposed;

    /// <summary>
    /// Initializes a new instance of the OpenXmlPackage class.
    /// </summary>
    private protected OpenXmlPackage()
    {
    }

    /// <summary>
    /// Gets the root part for the package.
    /// </summary>
    public virtual OpenXmlPart? RootPart => Features.GetRequired<IMainPartFeature>().Part;

    internal OpenSettings OpenSettings
    {
        get => field ??= new();
        set;
    }

    /// <summary>
    /// Gets a value indicating whether this package contains Transitional relationships converted from Strict.
    /// </summary>
    public bool StrictRelationshipFound => Features.Get<StrictNamespaceFeature>()?.Found ?? false;

    internal IPackage Package => Features.GetRequired<IPackageFeature>().Package;

    /// <summary>
    /// Gets the package properties.
    /// </summary>
    public IPackageProperties PackageProperties => Features.GetRequired<IPackageFeature>().Package.PackageProperties;

    /// <summary>
    /// Gets the FileAccess setting for the document.
    /// The current I/O access settings are: Read, Write, or ReadWrite.
    /// </summary>
    public FileAccess FileOpenAccess => Package.FileOpenAccess;

    /// <summary>
    /// Gets or sets the compression level for the content of the new part
    /// </summary>
    public CompressionOption CompressionOption { get; set; } = CompressionOption.Normal;

    /// <summary>
    /// Gets a <see cref="IPartExtensionFeature"/> part which provides a mapping from content type to part extension.
    /// </summary>
    internal IPartExtensionFeature PartExtensions => Features.GetRequired<IPartExtensionFeature>();

    /// <summary>
    /// Gets a value that indicates the maximum allowable number of characters in an Open XML part. A zero (0) value indicates that there are no limits on the size
    /// of the part. A non-zero value specifies the maximum size, in characters.
    /// </summary>
    /// <remarks>
    /// This property allows you to mitigate denial of service attacks where the attacker submits a package with an extremely large Open XML part. By limiting the size of a
    /// part, you can detect the attack and recover reliably.
    /// </remarks>
    public long MaxCharactersInPart => OpenSettings.MaxCharactersInPart;

    /// <summary>
    /// Gets a value that indicates how deep the elements of an Open XML part can be nested, where the root element is 1. A zero (0) value indicates that there is no limit.
    /// </summary>
    /// <remarks>
    /// Loading an element loads the ones in it by recursion, so a small file with thousands of tables in each other uses up the stack. That ends the process, and can't be caught.
    /// With a limit, reading such a part throws an <see cref="InvalidDataException"/>. It throws when the part is read, not when the package is opened.
    /// </remarks>
    public int MaxDepthInPart => OpenSettings.MaxDepthInPart;

    /// <summary>
    /// Gets a value indicating whether saving the package is supported by calling <see cref="Save"/>. Some platforms (such as .NET Core), have limited support for saving.
    /// If <c>false</c>, in order to save, the document and/or package needs to be fully closed and disposed and then reopened.
    /// </summary>
    public bool CanSave => Features.GetRequired<IPackageFeature>().Capabilities.HasFlag(PackageCapabilities.Save);

    /// <summary>
    /// Gets all the <see cref="DataPart"/> parts in the document package.
    /// </summary>
    public IEnumerable<DataPart> DataParts
    {
        get
        {
            LoadAllParts();
            return Features.GetRequired<IDataPartsFeature>().Parts;
        }
    }

    internal void LoadAllParts()
    {
        foreach (var part in GetAllParts())
        {
            // Force it to load
            _ = part.ChildrenRelationshipParts.Count;
        }
    }

    #region public methods

    /// <summary>
    /// Traverse parts in the <see cref="OpenXmlPackage"/> by breadth-first. Each part is returned once.
    /// </summary>
    public IEnumerable<OpenXmlPart> GetAllParts()
    {
        var visited = new HashSet<OpenXmlPart>();
        var queue = new Queue<OpenXmlPart>();

        // Enqueue child parts of the package.
        foreach (var idPartPair in Parts)
        {
            var item = idPartPair.OpenXmlPart;

            if (visited.Add(item))
            {
                queue.Enqueue(item);
            }
        }

        while (queue.Count > 0)
        {
            var part = queue.Dequeue();

            yield return part;

            foreach (var subIdPartPair in part.Parts)
            {
                var item = subIdPartPair.OpenXmlPart;

                if (visited.Add(item))
                {
                    queue.Enqueue(item);
                }
            }
        }
    }

    /// <summary>
    /// Adds the specified part to the document.
    /// Use the returned part to operate on the part added to the document.
    /// </summary>
    /// <typeparam name="T">A class that is derived from the OpenXmlPart class.</typeparam>
    /// <param name="part">The part to add to the document.</param>
    /// <returns>The added part in the document. Differs from the part that was passed as an argument.</returns>
    /// <exception cref="ArgumentOutOfRangeException">Thrown when the part is not allowed to be added.</exception>
    /// <exception cref="OpenXmlPackageException">Thrown when the part type already exists and multiple instances of the part type is not allowed.</exception>
    public override T AddPart<T>(T part)
    {
        ThrowIfObjectDisposed();

        if (Features.Get<IMainPartFeature>() is { } mainPart && part.RelationshipType == mainPart.RelationshipType && part.ContentType != mainPart.ContentType)
        {
            throw new ArgumentOutOfRangeException(ExceptionMessages.MainPartIsDifferent);
        }

        return (T)AddPartFrom(part, null);
    }

    /// <summary>
    /// Deletes all the parts with the specified part type from the package recursively.
    /// </summary>
    public void DeletePartsRecursivelyOfType<T>()
        where T : OpenXmlPart
    {
        ThrowIfObjectDisposed();
        DeletePartsRecursivelyOfTypeBase<T>();
    }

    #region methods to operate DataPart

    /// <summary>
    /// Creates a new <see cref="MediaDataPart"/> part in the document package.
    /// </summary>
    /// <param name="contentType">The content type of the new <see cref="MediaDataPart"/> part.</param>
    /// <returns>The added <see cref="MediaDataPart"/> part.</returns>
    public MediaDataPart CreateMediaDataPart(string contentType)
    {
        ThrowIfObjectDisposed();

        var mediaDataPart = new MediaDataPart(InternalOpenXmlPackage, contentType, extension: null);

        Features.GetRequired<IDataPartsFeature>().Add(mediaDataPart);

        return mediaDataPart;
    }

    /// <summary>
    /// Creates a new <see cref="MediaDataPart"/> part in the document package.
    /// </summary>
    /// <param name="contentType">The content type of the new <see cref="MediaDataPart"/> part.</param>
    /// <param name="extension">The part name extension (.dat, etc.) of the new <see cref="MediaDataPart"/> part.</param>
    /// <returns>The added <see cref="MediaDataPart"/> part.</returns>
    public MediaDataPart CreateMediaDataPart(string contentType, string extension)
    {
        ThrowIfObjectDisposed();

        var mediaDataPart = new MediaDataPart(InternalOpenXmlPackage, contentType, extension);

        Features.GetRequired<IDataPartsFeature>().Add(mediaDataPart);

        return mediaDataPart;
    }

    /// <summary>
    /// Creates a new <see cref="MediaDataPart"/> part in the document package.
    /// </summary>
    /// <param name="mediaDataPartType">The content type of the new <see cref="MediaDataPart"/> part.</param>
    /// <returns>The added <see cref="MediaDataPart"/> part.</returns>
    public MediaDataPart CreateMediaDataPart(MediaDataPartType mediaDataPartType)
    {
        ThrowIfObjectDisposed();

        var mediaDataPart = new MediaDataPart(InternalOpenXmlPackage, mediaDataPartType);

        Features.GetRequired<IDataPartsFeature>().Add(mediaDataPart);

        return mediaDataPart;
    }

    /// <summary>
    /// Deletes the specified <see cref="DataPart"/> from the document package.
    /// </summary>
    /// <param name="dataPart">The <see cref="DataPart"/> to be deleted.</param>
    /// <returns>Returns true if the part is successfully removed; otherwise returns false. This method also returns false if the part was not found or the parameter is null.</returns>
    /// <exception cref="InvalidOperationException">Thrown when <paramref name="dataPart"/> is referenced by another part in the document package.</exception>
    public bool DeletePart(DataPart dataPart)
    {
        ThrowIfObjectDisposed();

        if (dataPart.OpenXmlPackage != this)
        {
            throw new InvalidOperationException(ExceptionMessages.ForeignDataPart);
        }

        if (IsOrphanDataPart(dataPart))
        {
            // delete the part from the package
            dataPart.Destroy();
            return Features.GetRequired<IDataPartsFeature>().Remove(dataPart);
        }

        throw new InvalidOperationException(ExceptionMessages.DataPartIsInUse);
    }

    #endregion

    #endregion

    #region dispose related methods

    /// <summary>
    /// Thrown if an object is disposed.
    /// </summary>
    protected override void ThrowIfObjectDisposed() =>
        ObjectDisposedException.ThrowIf(isDisposed, this);

    /// <summary>
    /// Flushes the content, closes the document, and releases all resources. If the <see cref="OpenXmlPackage.AutoSave" /> property is <c>true</c>, the content will be saved before closing.
    /// </summary>
    /// <param name="disposing">Specify true to release both managed and unmanaged resources; false to release only unmanaged resources.</param>
    protected virtual void Dispose(bool disposing)
    {
        if (isDisposed)
        {
            return;
        }

        if (disposing)
        {
            var closing = Features.Get<IPackageEventsFeature>();

            closing?.OnChange(this, EventType.Closing);

            // Try to save contents of every part in the package
            SavePartContents(AutoSave);
            DeleteUnusedDataPartOnClose();

            Features.Get<IContainerDisposableFeature>()?.Dispose();

            closing?.OnChange(this, EventType.Closed);
            isDisposed = true;
        }
    }

    /// <summary>
    /// Flushes and saves the content, closes the document, and releases all resources.
    /// </summary>
    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }

    #endregion

    #region MC Staffs

    /// <summary>
    /// Gets the markup compatibility settings applied at loading time.
    /// </summary>
    public MarkupCompatibilityProcessSettings MarkupCompatibilityProcessSettings => OpenSettings.MarkupCompatibilityProcessSettings;
    #endregion

    #region Auto-Save functions

    /// <summary>
    /// Gets a value indicating whether the parts should be saved when disposed.
    /// </summary>
    public bool AutoSave => OpenSettings.AutoSave;

    void SavePartContents(bool save)
    {
        if (Features.Get<IPackageFeature>() is { Package: { } package })
        {
            if (package.FileOpenAccess == FileAccess.Read)
            {
                return; // do nothing if the package is open in read-only mode.
            }

            // When this.StrictRelationshipFound is true, we ignore the save argument to do the translation if isAnyPartChanged is true. That's the way to keep consistency.
            if (!save && !StrictRelationshipFound)
            {
                return; // do nothing if saving is false.
            }

            var saveFeature = Features.Get<ISaveFeature>();

            saveFeature?.Save(this);

            foreach (var part in GetAllParts())
            {
                saveFeature?.Save(part);

                TrySavePartContent(part);
            }
        }
    }

    // Check if the part content changed and save it if yes.
    static void TrySavePartContent(OpenXmlPart part)
    {
        // If StrictRelationshipFound is true, we need to update the part anyway.
        if (part.OpenXmlPackage.StrictRelationshipFound)
        {
            // For ISO Strict documents, we read and save the part anyway to translate the contents. The contents are translated when PartRootElement is being loaded.
            part.PartRootElement?.Save();
        }
        else
        {
            // For Transitional documents, we only save the 'changed' part.
            if (IsPartContentChanged(part) && part.PartRootElement is not null)
            {
                part.PartRootElement.Save();
            }
        }
    }

    // Check if the content of a part is changed.
    static bool IsPartContentChanged(OpenXmlPart part)
    {
        if (!part.IsRootElementLoaded)
        {
            // Markup compatibility is processed when the root element is loaded
            return part.OpenXmlPackage.MarkupCompatibilityProcessSettings.ProcessMode == MarkupCompatibilityProcessMode.ProcessAllParts &&
                   part.PartRootElement is not null;
        }

        // Handlers of these events can change the root element when it is about to be saved
        if (part.Features.Get<IPartRootEventsFeature>() is not null)
        {
            return true;
        }

        return part.RootElement.IsChanged();
    }

    #endregion

    #region internal methods related main part

    internal string MainPartContentType => Features.GetRequired<IMainPartFeature>().ContentType;

    /// <summary>
    /// Changes the type of the document.
    /// </summary>
    /// <typeparam name="T">The type of the document's main part.</typeparam>
    /// <remarks>The MainDocumentPart will be changed.</remarks>
    internal void ChangeDocumentTypeInternal<T>(T newMainPart)
        where T : OpenXmlPart
    {
        ThrowIfObjectDisposed();

        var mainPart = GetSubPartOfType<T>();
        var childParts = new Dictionary<string, OpenXmlPart>(StringComparer.Ordinal);

        if (mainPart is null)
        {
            throw new OpenXmlPackageException(ExceptionMessages.CannotChangeDocumentType);
        }

        try
        {
            using var memoryStream = mainPart.CopyToMemoryStream();
            var tempPart = AddExtendedPart("http://temp", MainPartContentType, ".xml");

            // Make a copy as we will remove old parts and need the originals later
            foreach (var idPartPair in mainPart.ChildrenRelationshipParts)
            {
                childParts.Add(idPartPair.Key, idPartPair.Value);
            }

            var referenceRelationships = mainPart.Features.GetRequired<IReferenceRelationshipsFeature>().Relationships.ToArray();

            var uri = mainPart.Uri;
            var id = GetIdOfPart(mainPart);
            var rootElement = mainPart.IsRootElementLoaded ? mainPart.PartRootElement : null;
            var isAsLoaded = rootElement?.IsAsLoaded == true;

            // remove the old part
            ChildrenRelationshipParts.Remove(id);
            mainPart.Destroy();

            // do not call this.InitPart( ).  copy the code here
            newMainPart.CreateInternal(this, null, MainPartContentType, uri);

            // add it and get the id
            ChildrenRelationshipParts.Add(newMainPart, id);

            // copy the stream back
            memoryStream.Position = 0;
            newMainPart.FeedData(memoryStream);

            // Changes that aren't saved yet are only in the elements, so those have to move as well
            if (rootElement is not null)
            {
                newMainPart.SetDomTree(rootElement);
                rootElement.IsAsLoaded = isAsLoaded;
            }

            // add back all relationships
            foreach (var idPartPair in childParts)
            {
                newMainPart.ChildrenRelationshipParts.Add(idPartPair.Value, idPartPair.Key);
            }

            foreach (var externalRel in referenceRelationships.OfType<ExternalRelationship>())
            {
                newMainPart.AddExternalRelationship(externalRel.RelationshipType, externalRel.Uri, externalRel.Id);
            }

            foreach (var hyperlinkRel in referenceRelationships.OfType<HyperlinkRelationship>())
            {
                newMainPart.AddHyperlinkRelationship(hyperlinkRel.Uri, hyperlinkRel.IsExternal, hyperlinkRel.Id);
            }

            foreach (var dataPartReference in referenceRelationships.OfType<DataPartReferenceRelationship>())
            {
                newMainPart.AddDataPartReferenceRelationship(dataPartReference);
            }

            // delete the temp part
            id = GetIdOfPart(tempPart);
            ChildrenRelationshipParts.Remove(id);
            tempPart.Destroy();
        }
        catch (OpenXmlPackageException e)
        {
            throw new OpenXmlPackageException(ExceptionMessages.CannotChangeDocumentType, e);
        }
        catch (SystemException e)
        {
            throw new OpenXmlPackageException(ExceptionMessages.CannotChangeDocumentTypeSerious, e);
        }
    }

    #endregion

    #region internal methods

    internal sealed override OpenXmlPackage InternalOpenXmlPackage => this;

    internal sealed override OpenXmlPart? ThisOpenXmlPart => null;

    internal override IRelationshipCollection Relationships => Package.Relationships;

    // find all reachable parts from the package root, the dictionary also used for cycle reference defense
    internal sealed override void FindAllReachableParts(IDictionary<OpenXmlPart, bool> reachableParts)
    {
        ThrowIfObjectDisposed();

        foreach (var part in ChildrenRelationshipParts.Parts)
        {
            if (!reachableParts.ContainsKey(part))
            {
                part.FindAllReachableParts(reachableParts);
            }
        }
    }

    // create the metro part in the package with the CompressionOption
    internal IPackagePart CreateMetroPart(Uri partUri, string contentType) => Features.GetRequired<IPackageFeature>().Package.CreatePart(partUri, contentType, CompressionOption);

    #endregion

    #region methods on DataPart

    static bool IsOrphanDataPart(DataPart dataPart) => !dataPart.GetDataPartReferenceRelationships().Any();

    /// <summary>
    /// Deletes all DataParts that are not referenced by any media, audio, or video reference relationships.
    /// </summary>
    void DeleteUnusedDataPartOnClose()
    {
        var dataParts = Features.GetRequired<IDataPartsFeature>();

        if (dataParts.Count > 0)
        {
            var dataPartSet = new HashSet<DataPart>();
            foreach (var dataPart in dataParts.Parts)
            {
                dataPartSet.Add(dataPart);
            }

            // first, see if there are any reference in package level.
            foreach (var dataPartReferenceRelationship in DataPartReferenceRelationships)
            {
                dataPartSet.Remove(dataPartReferenceRelationship.DataPart);
                if (dataPartSet.Count == 0)
                {
                    // No more DataPart in the set. All DataParts are referenced somewhere.
                    return;
                }
            }

            // for each part in the package, check the DataPartReferenceRelationships.
            foreach (var openXmlPart in GetAllParts())
            {
                foreach (var dataPartReferenceRelationship in openXmlPart.DataPartReferenceRelationships)
                {
                    dataPartSet.Remove(dataPartReferenceRelationship.DataPart);
                    if (dataPartSet.Count == 0)
                    {
                        // No more DataPart in the set. All DataParts are referenced somewhere.
                        return;
                    }
                }
            }

            foreach (var dataPart in dataPartSet)
            {
                // delete the part from the package
                dataPart.Destroy();
                Features.GetRequired<IDataPartsFeature>().Remove(dataPart);
            }
        }
    }

    internal DataPart AddDataPartToList(DataPart dataPart)
    {
        Features.GetRequired<IDataPartsFeature>().Add(dataPart);
        return dataPart;
    }

    #endregion

    /// <summary>
    /// Saves the contents of all parts and relationships that are contained in the OpenXml package, if <see cref="FileOpenAccess"/> is <see cref="FileAccess.ReadWrite"/>.
    /// Some platforms do not support saving due to limitations in <see cref="System.IO.Packaging.Package"/>, so please query <see cref="CanSave"/> at runtime to know if
    /// full saving will be supported without closing and disposing of the <see cref="OpenXmlPackage"/>.
    /// </summary>
    public void Save()
    {
        ThrowIfObjectDisposed();

        if (Features.Get<IPackageFeature>() is { Package: { FileOpenAccess: FileAccess.ReadWrite } package })
        {
            lock (Features.GetRequired<ILockFeature>().SyncLock)
            {
                SavePartContents(true);

                var hadProperties = FindPropertiesRelationship() is not null;
                package.Save();

                // The package adds the part for the properties when it saves the first ones. Without loading it here,
                // it could be added a second time, and a clone wouldn't have it.
                if (!hadProperties && FindPropertiesRelationship() is { } added)
                {
                    ChildrenRelationshipParts.Load(added);
                }
            }
        }
    }

    IPackageRelationship? FindPropertiesRelationship()
        => Relationships.FirstOrDefault(_ => _.RelationshipType == CoreFilePropertiesPart.RelationshipTypeConstant);

    /// <inheritdoc/>
    public override IFeatureCollection Features => _features ??= new PackageFeatureCollection(this);

    /// <summary>
    /// Determines whether the provided stream represents an encrypted Office Open XML file.
    /// </summary>
    /// <param name="inputStream">The <see cref="Stream"/> to check. The stream must be seekable and not null.</param>
    /// <returns>
    /// <c>true</c> if the stream is an encrypted Office file (either OLE Compound File or contains an encrypted package part); otherwise, <c>false</c>.
    /// </returns>
    /// <exception cref="ArgumentException">Thrown if <paramref name="inputStream"/> is not seekable.</exception>
    /// <remarks>
    /// This method checks for the OLE Compound File signature at the start of the stream, which is used for encrypted Office files.
    /// If not found, it attempts to open the stream as an OPC package and checks for the presence of an encrypted package part.
    /// The stream position is restored after the check.
    /// </remarks>
    public static bool IsEncryptedOfficeFile(Stream inputStream)
    {
        if (!inputStream.CanSeek)
        {
            throw new ArgumentException("Stream must be seekable.");
        }

        var originalPosition = inputStream.Position;

        try
        {
            var header = new byte[8];
            inputStream.Seek(0, SeekOrigin.Begin);
            var read = inputStream.Read(header, 0, header.Length);
            inputStream.Seek(originalPosition, SeekOrigin.Begin);

            // OLE Compound File signature for encrypted Office files
            if (read == 8 && header.SequenceEqual(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }))
            {
                return true;
            }

            // If not OLE, try to open as package and check for encrypted part
            try
            {
                using var package = System.IO.Packaging.Package.Open(inputStream, FileMode.Open, FileAccess.Read);
                foreach (var part in package.GetParts())
                {
                    if (part.ContentType.Equals("application/vnd.openxmlformats-officedocument.encrypted-package", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            catch
            {
                return false;
            }

            return false;
        }
        finally
        {
            inputStream.Seek(originalPosition, SeekOrigin.Begin);
        }
    }

    /// <summary>
    /// Determines whether the file at the specified path is an encrypted Office Open XML file.
    /// </summary>
    /// <param name="filePath">The path to the file to check. Must not be null.</param>
    /// <returns>
    /// <c>true</c> if the file is an encrypted Office file (either OLE Compound File or contains an encrypted package part); otherwise, <c>false</c>.
    /// </returns>
    /// <remarks>
    /// This method opens the file at the specified path and checks its contents using <see cref="IsEncryptedOfficeFile(Stream)"/>.
    /// </remarks>
    public static bool IsEncryptedOfficeFile(string filePath)
    {
        using var fileStream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
        return IsEncryptedOfficeFile(fileStream);
    }
}
