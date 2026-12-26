# Upgrading from OpenXmlHtml

[OpenXmlHtml](https://github.com/Papyrine/OpenXmlHtml) is now the `OfficeOpenXml.Html` package. It uses `OfficeOpenXml`, where OpenXmlHtml uses `DocumentFormat.OpenXml` and `OpenXmlKit`.

The types and their members are the same as in OpenXmlHtml 2.0, so the upgrade is replacing package references and namespaces.


## Before starting

**Frameworks.** .NET 10 or later is needed, as with OpenXmlHtml 2.0. OpenXmlHtml 1.7.8 was the last version to support .NET Framework. The `OfficeOpenXml` package supports .NET Framework 4.7.2, but `OfficeOpenXml.Html` doesn't.

**The rest of the project.** The converters take and return objects from `OfficeOpenXml`, such as `MainDocumentPart`, `Paragraph` and `Cell`. So code that passes them objects from `DocumentFormat.OpenXml` has to move to `OfficeOpenXml` at the same time. The steps below include that.

**Other packages.** Check for packages that take or return objects from `DocumentFormat.OpenXml`. They won't accept the ones from this library, even though the type names are the same. Either wait for a version that uses `OfficeOpenXml`, or pass the document between them as a stream:

```cs
// OpenXmlHtml, or a package that uses DocumentFormat.OpenXml
using var stream = new MemoryStream();
OpenXmlHtml.WordHtmlConverter.ConvertToDocx("<p>From the old package</p>", stream);

// This library
stream.Position = 0;
using var document = OfficeOpenXml.Packaging.WordprocessingDocument.Open(stream, isEditable: true);
var main = document.MainDocumentPart!;
OfficeOpenXml.Html.WordHtmlConverter.AppendHtml(main.Document!.Body!, "<p>From the new one</p>", main);
```

**Upgrading in parts.** One project can reference both `OpenXmlHtml` and `OfficeOpenXml.Html` while it is being moved. A file that imports both namespaces gets ambiguous names (CS0104), so import only one in each file.

**License.** `OfficeOpenXml.Html` has the MIT license. The OpenXmlHtml package has the Open Source Maintenance Fee EULA, and checks for sponsorship when a project that uses it is built. `OfficeOpenXml.Html` doesn't.


## 1. Replace the packages

```diff
-<PackageReference Include="OpenXmlHtml" Version="2.0.0" />
-<PackageReference Include="DocumentFormat.OpenXml" Version="3.5.1" />
+<PackageReference Include="OfficeOpenXml.Html" Version="0.2.0" />
```

`OfficeOpenXml.Html` brings in `OfficeOpenXml`. If the project references both, use the same version, because they are released together.

If the project also uses `OpenXmlKit`, follow [Upgrading from OpenXmlKit](UpgradeFromOpenXmlKit.md) as well. That includes projects that only have it because OpenXmlHtml brought it in.

Properties that start with `Papyrine_`, such as `Papyrine_GitHubSponsorAccount` and `Papyrine_SponsorshipExemption`, were for the sponsorship check. Remove them if no other package from Papyrine needs them.


## 2. Replace the namespaces

| Before | After |
|---|---|
| `OpenXmlHtml` | `OfficeOpenXml.Html` |
| `DocumentFormat.OpenXml`, and every namespace that starts with it | `OfficeOpenXml` |

To do that with find and replace, use these regular expressions. Include any `<Using>` items in project files, as well as the code.

| | Find | Replace with |
|--:|---|---|
| 1 | `\bOpenXmlHtml\b` | `OfficeOpenXml.Html` |
| 2 | `DocumentFormat\.OpenXml` | `OfficeOpenXml` |

Check what the first one changed, because it also matches links to the old repository, and projects or namespaces with a name such as `MyApp.OpenXmlHtml`.


## 3. Check what behaves differently

The same HTML is converted to the same elements as by OpenXmlHtml 2.0.0, with the same defaults: images from the web and from local files are still blocked until `HtmlConvertSettings` allows them.

What is different comes from the change of library:

* Editing a document only writes the parts that were changed. Before, parts that were only read were written again too, which could change their formatting but not what they mean. To write a part anyway, for example because the saved XML is compared or hashed, call `Save()` on its root element.
* `OpenXmlValidator` can report errors that `DocumentFormat.OpenXml` missed. That and the other fixes are listed in [Differences from Open-XML-SDK](Differences.md#bug-fixes).

When upgrading from a version before 2.0.0, the output can also differ because of changes that were made to OpenXmlHtml since. They are in [its releases](https://github.com/Papyrine/OpenXmlHtml/releases). Upgrading to OpenXmlHtml 2.0.0 first keeps those apart from this move.


## More

* [HTML](Html.md) covers converting HTML with `OfficeOpenXml.Html`.
* [The feature matrix](html-features.md) lists the HTML elements and CSS properties that are supported.
