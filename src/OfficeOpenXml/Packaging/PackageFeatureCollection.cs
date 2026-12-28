// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class PackageFeatureCollection(OpenXmlPackage package) :
    FeatureCollectionBase(FeatureCollection.Default),
    IPartFactoryFeature,
    IApplicationTypeFeature,
    IDisposableFeature,
    IContainerDisposableFeature,
    ISaveFeature,
    IDataPartsFeature,
    IPartsFeature,
    ILockFeature
{
    Action<OpenXmlPartContainer>? save;

    // Each part adds one. A list, because adding to a delegate copies all that it already has.
    List<Action>? disposables;

    LinkedList<DataPart>? dataParts;
    Dictionary<Uri, OpenXmlPart>? parts;

    IPartUriFeature? partUriFeature;
    AnnotationsFeature? annotationFeature;
    IPartExtensionFeature? partExtensionFeature;

    static readonly Type[] known = [typeof(IPartUriFeature), typeof(AnnotationsFeature), typeof(IPartExtensionFeature)];

    protected OpenXmlPackage Package { get; } = package;

    ApplicationType IApplicationTypeFeature.Type => ApplicationType.None;

    protected override object? GetKnown(Type key)
    {
        if (key == typeof(IPartUriFeature))
        {
            return partUriFeature ??= new PackagePartUriHelper(this.GetRequired<IPackageFeature>().Package);
        }

        if (key == typeof(AnnotationsFeature))
        {
            return annotationFeature ??= new();
        }

        if (key == typeof(IPartExtensionFeature))
        {
            return partExtensionFeature ??= new PartExtensionProvider();
        }

        return null;
    }

    protected override IEnumerable<Type> KnownTypes => known;

    OpenXmlPart? IPartFactoryFeature.Create(string relationshipType) => null;

    void IDisposableFeature.Register(Action disposable) => (disposables ??= []).Add(disposable);

    void IContainerDisposableFeature.Dispose()
    {
        if (disposables is null)
        {
            return;
        }

        // What was added last can use what was added before it
        for (var i = disposables.Count - 1; i >= 0; i--)
        {
            disposables[i]();
        }

        disposables = null;
    }

    void ISaveFeature.Save(OpenXmlPartContainer container)
        => save?.Invoke(container);

    void ISaveFeature.Register(Action<OpenXmlPartContainer> container)
        => save += container;

    bool IDataPartsFeature.TryGetDataPart(Uri uri, [MaybeNullWhen(false)] out DataPart dataPart)
    {
        if (dataParts is not null)
        {
            foreach (var part in dataParts)
            {
                if (part.Uri == uri)
                {
                    dataPart = part;
                    return true;
                }
            }
        }

        dataPart = null;
        return false;
    }

    IEnumerable<DataPart> IDataPartsFeature.Parts => dataParts ?? Enumerable.Empty<DataPart>();

    int IDataPartsFeature.Count => dataParts?.Count ?? 0;

    Lock ILockFeature.SyncLock { get; } = new();

    void IDataPartsFeature.Add(DataPart dataPart)
        => (dataParts ??= new()).AddLast(dataPart);

    bool IPartsFeature.TryGetPart(Uri uri, [MaybeNullWhen(false)] out OpenXmlPart part)
    {
        if (parts is null)
        {
            part = null;
            return false;
        }

        return parts.TryGetValue(uri, out part);
    }

    void IPartsFeature.Add(Uri uri, OpenXmlPart part)
        => (parts ??= []).Add(uri, part);

    bool IDataPartsFeature.Remove(DataPart dataPart)
    {
        if (dataParts is null)
        {
            return false;
        }

        return dataParts.Remove(dataPart);
    }

    bool IPartsFeature.Contains(Uri uri)
        => parts?.ContainsKey(uri) ?? false;
}
