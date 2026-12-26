// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

sealed class FilePackageFeature : StreamPackageFeature,
    IPackageStreamFeature
{
    readonly string path;

    public FilePackageFeature(string path, PackageOpenMode mode)
        : base(CreateStream(path, mode), mode, isOwned: true) => this.path = path;

    static FileStream CreateStream(string path, PackageOpenMode openMode)
    {
        var access = openMode == PackageOpenMode.Read ? FileAccess.Read : FileAccess.ReadWrite;
        var mode = openMode switch
        {
            PackageOpenMode.Create => FileMode.Create,
            PackageOpenMode.Read => FileMode.Open,
            PackageOpenMode.ReadWrite => FileMode.Open,
            _ => throw new NotImplementedException(),
        };
        var share = openMode == PackageOpenMode.Read ? FileShare.Read : FileShare.None;

        return File.Open(path, mode, access, share);
    }

    protected override Stream GetStream(FileMode mode, FileAccess access)
    {
        if (path is null)
        {
            return Stream;
        }

        if (Mode == mode && Access == access)
        {
            return Stream;
        }

        // A file that was opened for reading is never opened for writing. What has to be written, such as
        // the rewritten target of a malformed link, goes to a copy of it, which UseCopyOfStream makes first.
        if (Access == FileAccess.Read && access != FileAccess.Read)
        {
            return Stream;
        }

        // Once the package uses a copy of the file, it doesn't go back to the file
        if (IsReplaced)
        {
            return Stream;
        }

        DisposeStreamIfOwned();

        var share = access == FileAccess.ReadWrite ? FileShare.None : FileShare.Read;

        return File.Open(path, mode, access, share);
    }
}
