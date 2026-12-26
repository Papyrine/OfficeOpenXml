# Upgrading from OpenXmlKit

[OpenXmlKit](https://github.com/Papyrine/OpenXmlKit) is now part of this library. The `OfficeOpenXml` package replaces both `OpenXmlKit` and `DocumentFormat.OpenXml`.

The types and their members are nearly all the same as in OpenXmlKit 1.2, so most of the upgrade is replacing package references and namespaces. The [NuGet package](/readme.md#nuget-package) section of the readme says which versions are released.


## Before starting

**Frameworks.** Every framework that OpenXmlKit supports is supported. .NET Framework 4.7.2 is supported too, where OpenXmlKit needs 4.8.

**Other packages.** Check for packages that take or return objects from `OpenXmlKit` or `DocumentFormat.OpenXml`. They won't accept the ones from this library, even though the type names are the same. Either wait for a version that uses `OfficeOpenXml`, or pass the document between them as bytes:

```cs
// From OpenXmlKit, or a package that uses it
byte[] bytes = oldDocument.ToArray();

// Into this library
using var document = OfficeOpenXml.Word.Document.OpenForAppend(bytes);
```

**Upgrading in parts.** One project can reference both `OpenXmlKit` and `OfficeOpenXml` while it is being moved. If it sets both `OpenXmlKitAliases` and `OfficeOpenXmlAliases`, give them different values, because the same value defines each alias twice.

**EPPlus.** [EPPlus](https://github.com/EPPlusSoftware/EPPlus) also uses the `OfficeOpenXml` namespace, so some type names could be ambiguous in a project that uses both.


## 1. Replace the packages

```diff
-<PackageReference Include="OpenXmlKit" Version="1.2.1" />
-<PackageReference Include="DocumentFormat.OpenXml" Version="3.5.1" />
+<PackageReference Include="OfficeOpenXml" Version="0.1.0" />
```

Also remove `DocumentFormat.OpenXml.Framework`, `DocumentFormat.OpenXml.Features` and `DocumentFormat.OpenXml.Linq`, which are included.

If the project uses [aliases](Word.md#name-collisions), rename the property:

```diff
-<OpenXmlKitAliases>W</OpenXmlKitAliases>
+<OfficeOpenXmlAliases>W</OfficeOpenXmlAliases>
```

On .NET Framework, OpenXmlKit also brought in `System.Memory`. This package doesn't, so add a reference to it if the project's own code uses types such as `Span<T>`.


## 2. Replace the namespaces

| Before | After |
|---|---|
| `OpenXmlKit.Word` | `OfficeOpenXml.Word` |
| `OpenXmlKit.Streaming` | `OfficeOpenXml.Streaming` |
| `Length`, `Toggle`, `Width` and `WidthUnit` in `OpenXmlKit` | `OfficeOpenXml.Word` |
| `XmlChars` in `OpenXmlKit` | `OfficeOpenXml` |
| `DocumentFormat.OpenXml`, and every namespace that starts with it | `OfficeOpenXml` |

To do that with find and replace, use these regular expressions in this order. Include any `<Using>` items in project files, as well as the code.

| | Find | Replace with |
|--:|---|---|
| 1 | `OpenXmlKit\.(Length\|Toggle\|Width\|WidthUnit)\b` | `OfficeOpenXml.Word.$1` |
| 2 | `OpenXmlKit` | `OfficeOpenXml` |
| 3 | `DocumentFormat\.OpenXml` | `OfficeOpenXml` |


## 3. Fix what doesn't compile

**`using OfficeOpenXml;` is there twice (CS0105).** The file imported both `OpenXmlKit` and `DocumentFormat.OpenXml`. Delete one.

**`Length`, `Toggle`, `Width` or `WidthUnit` can't be found.** The file imported `OpenXmlKit` but not `OpenXmlKit.Word`. Add `using OfficeOpenXml.Word;`.

**`Paragraph`, `Table` or another type is ambiguous (CS0104).** The file now imports both `OfficeOpenXml.Word` and `OfficeOpenXml.Wordprocessing`. Import only the types it needs:

```cs
using Length = OfficeOpenXml.Word.Length;
```

If it needs many of them, turn on the [aliases](Word.md#name-collisions) instead.

**`WXmlChars` or `WordXmlChars` can't be found.** `XmlChars` has no alias, because its name isn't used anywhere else. Use `XmlChars`, with `using OfficeOpenXml;`.

**`Color.TryParse`, `Color.TryParseArgb` or `XmlChars.Strip` doesn't take a `ReadOnlySpan<char>`.** On .NET Framework they only take a string. On .NET they take both.


## 4. Check what behaves differently

Documents are written the same way as by OpenXmlKit 1.2.1. These are different:

* Editing a document only writes the parts that were changed. Before, parts that were only read were written again too, which could change their formatting but not what they mean. To write a part anyway, for example because the saved XML is compared or hashed, call `Save()` on its root element.
* Passing null where it isn't allowed throws an `ArgumentNullException`. It was usually a `NullReferenceException`.
* When upgrading from OpenXmlKit 1.2.0 or older, `OfficeOpenXml.Streaming` writes empty text as `<x:t />` rather than `<x:t></x:t>`. They mean the same, but tests that compare the XML will notice. OpenXmlKit 1.2.1 already made this change.
* `OpenXmlValidator` can report errors that `DocumentFormat.OpenXml` missed. That and the other fixes are listed in [Differences from Open-XML-SDK](Differences.md#bug-fixes).


## From OpenXmlStreaming

The OpenXmlStreaming package became `OpenXmlKit.Streaming`, and its types and members are the same here too. Replace the `OpenXmlStreaming` and `DocumentFormat.OpenXml` package references with `OfficeOpenXml`. In the code, replace `OpenXmlStreaming` with `OfficeOpenXml.Streaming`, and `DocumentFormat.OpenXml` with `OfficeOpenXml`.


## More

* [Word documents](Word.md) covers building and reading with `OfficeOpenXml.Word`.
* [Streaming](Streaming.md) covers writing files with `OfficeOpenXml.Streaming`.
