# IsolatedStorageException on .NET Framework

Saving a large document on .NET Framework can throw this:

```
System.IO.IsolatedStorage.IsolatedStorageException: Unable to determine the identity of domain.
   at System.IO.IsolatedStorage.IsolatedStorage._GetAccountingInfo(...)
   ...
   at MS.Internal.IO.Packaging.PackagingUtilities.CreateUserScopedIsolatedStorageFileStreamWithRandomName(...)
   at MS.Internal.IO.Packaging.SparseMemoryStream.SwitchModeIfNecessary()
   ...
   at OfficeOpenXml.Packaging.OpenXmlPackage.Dispose()
```

.NET Framework moves large parts from memory to isolated storage. That needs an `AppDomain` with enough evidence to identify it, which code that is hosted by another app may not have. Add-ins and extensions are the usual cases.

It doesn't happen on .NET, which keeps the parts in memory.

In such an `AppDomain`, the relationships of a part that has more than 1,000 of them, such as links, are only complete after the document is closed. Until then, what `Save` wrote can't be read.


## Workaround

Do the work in another `AppDomain`, which is created with the evidence. `Extension` is the class that uses this library. Like the class here, it inherits from `MarshalByRefObject`.

<!-- snippet: IsolatedStorageWorkaround -->
<a id='snippet-IsolatedStorageWorkaround'></a>
```cs
public class ExtensionWithAppDomain : MarshalByRefObject, IExtension
{
    readonly IExtension inner;

    public ExtensionWithAppDomain()
    {
        var evidence = new Evidence();
        evidence.AddHostEvidence(new Zone(SecurityZone.MyComputer));

        var domain = AppDomain.CreateDomain($"{AppDomain.CurrentDomain.FriendlyName}_Evidence", evidence);
        inner = (IExtension) domain.CreateInstanceAndUnwrap(typeof(Extension).Assembly.FullName, typeof(Extension).FullName);
    }

    public void Run() => inner.Run();
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Samples/IsolatedStorageSample.cs#L39-L57' title='Snippet source file'>snippet source</a> | <a href='#snippet-IsolatedStorageWorkaround' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Anything that is passed between the two domains is serialized, unless it also inherits from `MarshalByRefObject`. To keep that fast, do as much of the work as possible in the new domain, and pass little in and out.
