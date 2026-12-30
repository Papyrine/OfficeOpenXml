// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Compression;

class StreamPackageFeature : PackageFeatureBase,
    IDisposable
{
    Package package;

    // Null from when it is disposed until the next one is opened, and after that when opening it failed
    Stream? stream;

    // What the package writes to, which can still be the previous stream when the package is closed. Null when it is only read.
    WriteTrackingStream? output;
    bool disposedValue;
    bool isOwned;

    public StreamPackageFeature(Stream stream, PackageOpenMode openMode, bool isOwned = false)
    {
        if (!stream.CanRead)
        {
            throw new OpenXmlPackageException(ExceptionMessages.StreamAccessModeShouldRead);
        }

        if (openMode != PackageOpenMode.Read && !stream.CanWrite)
        {
            throw new OpenXmlPackageException(ExceptionMessages.StreamAccessModeShouldBeWrite);
        }

        // The rest needs a stream that can seek, such as to read the archive a second time. On .NET, opening a package copies
        // a stream that can't to memory as well, so this only does it earlier. On .NET Framework, opening one throws.
        if (openMode == PackageOpenMode.Read && !stream.CanSeek)
        {
            var copy = new MemoryStream();
            stream.CopyTo(copy);
            copy.Position = 0;
            stream = copy;
        }

        // Ensure the stream we're operating on is readonly if that is the requested mode
        this.stream = openMode == PackageOpenMode.Read && stream.CanWrite ? new ReadOnlyStream(stream) : stream;

        var initialMode = openMode switch
        {
            PackageOpenMode.Create => FileMode.Create,
            PackageOpenMode.Read => FileMode.Open,
            PackageOpenMode.ReadWrite => FileMode.OpenOrCreate,
            _ => throw new NotImplementedException(),
        };

        // Only the initial should create, after that, it should be open
        Mode = initialMode == FileMode.Create ? Mode = FileMode.Open : initialMode;
        Access = openMode == PackageOpenMode.Read ? FileAccess.Read : FileAccess.ReadWrite;

        try
        {
            // Not InitializePackage, because that can ask GetStream for another stream than the one passed in
            OpenPackage(this.stream, initialMode, Access);
        }
        catch when (isOwned)
        {
            if (OpenXmlPackage.IsEncryptedOfficeFile(this.stream))
            {
                this.stream.Dispose();
                throw new OpenXmlPackageException(ExceptionMessages.EncryptedPackageNotSupported);
            }

            this.stream.Dispose();
            throw;
        }

        this.isOwned = isOwned;
    }

    protected FileAccess Access { get; }

    protected FileMode Mode { get; }

    // Whether the package now uses another stream than the one it was opened on
    protected bool IsReplaced { get; private set; }

    public Stream Stream
    {
        get => stream!;
        set
        {
            if (SetStream(value))
            {
                // Once we set a new stream, it will be owned by the package
                isOwned = true;
                IsReplaced = true;

                Reload();
            }
        }
    }

    [MemberNotNull(nameof(stream))]
    bool SetStream(Stream stream)
    {
        if (this.stream == stream)
        {
            return false;
        }

        DisposeStreamIfOwned();

        this.stream = stream;
        return true;
    }

    protected void DisposeStreamIfOwned()
    {
        if (isOwned)
        {
            stream?.Dispose();
            stream = null;
        }
    }

    protected virtual Stream GetStream(FileMode mode, FileAccess access) => Stream;

    void InitializePackage(FileMode? mode, FileAccess? access)
    {
        mode ??= Mode;
        access ??= Access;

        ClosePackage();

        if (stream is null || Mode != mode || Access != access)
        {
            SetStream(GetStream(mode.Value, access.Value));
        }

        OpenPackage(stream, mode.Value, access.Value);
    }

    [MemberNotNull(nameof(package))]
    void OpenPackage(Stream stream, FileMode mode, FileAccess access)
    {
        try
        {
            output = access == FileAccess.Read ? null : new WriteTrackingStream(stream);
            package = Package.Open(output ?? stream, mode, access);
        }
        catch (ArgumentException ex)
        {
            throw new OpenXmlPackageException(ExceptionMessages.FailedToOpenPackage, ex);
        }
        catch (XmlException ex)
        {
            // Opening a package reads no other XML. The relationships are read when something asks for them.
            throw new OpenXmlPackageException(ExceptionMessages.InvalidContentTypes, ex);
        }

        if (mode != FileMode.Create && FindIgnoredRelationships(package, stream) is { } ignored)
        {
            // The package isn't closed, because that can write to a stream that was opened for writing
            throw new OpenXmlPackageException(SR.Format(ExceptionMessages.RelationshipsWithoutContentType, ignored));
        }
    }

    void ClosePackage()
    {
        AddCorePropertiesPart();
        package.Close();
        NormalizeOutput();
    }

    // A document that was opened for editing and not changed isn't written, and has to stay as it is
    protected override void NormalizeOutput()
    {
        if (output is {IsWritten: true})
        {
            ZipHeaders.Normalize(output);
            output.IsWritten = false;
        }
    }

    static readonly Uri packageRelationships = new("/_rels/.rels", UriKind.Relative);

    // System.IO.Packaging only knows the entries that [Content_Types].xml gives a content type, whether with
    // a Default or an Override. The relationships of some packages aren't among them, so they were ignored
    // without an error, and the document seemed to have no parts, or none but the main one.
    static string? FindIgnoredRelationships(Package package, Stream stream)
    {
        // A Default gives all relationships their content type, so when those of a part are known, the others are as well.
        // Nearly every package has both, so the archive is only read a second time for the ones without.
        var knowsOwn = package.PartExists(packageRelationships);
        if ((knowsOwn && package.GetParts().Any(_ => IsRelationshipsOfPart(_.Uri.OriginalString))) ||
            !stream.CanSeek ||
            stream.Length == 0)
        {
            return null;
        }

        var position = stream.Position;

        try
        {
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

            foreach (var entry in archive.Entries)
            {
                var name = $"/{entry.FullName}";
                if (knowsOwn ? IsRelationshipsOfPart(name) : IsRelationshipsOfPackage(name))
                {
                    return name;
                }
            }

            return null;
        }
        finally
        {
            stream.Position = position;
        }
    }

    // Part names don't depend on case
    static bool IsRelationshipsOfPackage(string name) =>
        string.Equals(name, "/_rels/.rels", StringComparison.OrdinalIgnoreCase);

    static bool IsRelationshipsOfPart(string name) =>
        name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) &&
        name.Contains("/_rels/", StringComparison.OrdinalIgnoreCase) &&
        !IsRelationshipsOfPackage(name);

    protected override Package Package => package;

    public override PackageCapabilities Capabilities => base.Capabilities | PackageCapabilities.Reload;

    public override void Reload(FileMode? mode = null, FileAccess? access = null)
    {
        InitializePackage(mode, access);
        UpdateCachedItems();
    }

    protected virtual void Dispose(bool disposing)
    {
        if (!disposedValue)
        {
            if (disposing)
            {
                ClosePackage();

                if (isOwned)
                {
                    stream?.Dispose();
                }
            }

            disposedValue = true;
        }
    }

    public void Dispose()
    {
        Dispose(disposing: true);
        GC.SuppressFinalize(this);
    }

    public override void Register(IFeatureCollection features)
    {
        base.Register(features);

        features.Set(this);
        features.GetRequired<IDisposableFeature>().Register(this);
    }
}
