using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Annotations are objects of any type attached to elements and parts. One is stored as it is, several in an array.
/// </summary>
public class AnnotationTests
{
    [Test]
    public async Task OneAnnotation()
    {
        var element = new Paragraph();
        await Assert.That(element.Annotation<string>()).IsNull();
        await Assert.That(element.Annotation(typeof(string))).IsNull();
        await Assert.That(element.Annotations(typeof(string))).IsEmpty();

        element.AddAnnotation("one");

        await Assert.That(element.Annotation<string>()).IsEqualTo("one");
        await Assert.That(element.Annotation<Version>()).IsNull();
        await Assert.That(element.Annotation(typeof(string))).IsEqualTo("one");
        await Assert.That(element.Annotation(typeof(IEnumerable<char>))).IsEqualTo("one");
        await Assert.That(element.Annotation(typeof(Version))).IsNull();
        await Assert.That(element.Annotations<string>()).IsEquivalentTo(["one"]);
        await Assert.That(element.Annotations(typeof(string))).IsEquivalentTo(new object[] { "one" });
        await Assert.That(element.Annotations(typeof(Version))).IsEmpty();

        // Others are kept
        element.RemoveAnnotations<Version>();
        element.RemoveAnnotations(typeof(Version));
        await Assert.That(element.Annotation<string>()).IsEqualTo("one");

        element.RemoveAnnotations(typeof(string));
        await Assert.That(element.Annotation<string>()).IsNull();

        element.AddAnnotation("two");
        element.RemoveAnnotations<string>();
        await Assert.That(element.Annotation<string>()).IsNull();
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task SeveralAnnotations(bool generic)
    {
        var element = new Paragraph();
        var version = new Version(1, 2);
        element.AddAnnotation("one");
        element.AddAnnotation(version);
        element.AddAnnotation("two");

        await Assert.That(element.Annotation<Version>()).IsEqualTo(version);
        await Assert.That(element.Annotation(typeof(Version))).IsEqualTo(version);
        await Assert.That(element.Annotation<Uri>()).IsNull();
        await Assert.That(element.Annotation(typeof(Uri))).IsNull();
        await Assert.That(element.Annotations<string>()).IsEquivalentTo(["one", "two"]);
        await Assert.That(element.Annotations(typeof(string))).IsEquivalentTo(new object[] { "one", "two" });

        Remove<string>();
        await Assert.That(element.Annotations<object>()).IsEquivalentTo(new object[] { version });

        // Room that was freed is used again
        element.AddAnnotation("three");
        await Assert.That(element.Annotations<object>()).IsEquivalentTo(new object[] { version, "three" });

        Remove<object>();
        await Assert.That(element.Annotations<object>()).IsEmpty();

        void Remove<T>()
            where T : class
        {
            if (generic)
            {
                element.RemoveAnnotations<T>();
            }
            else
            {
                element.RemoveAnnotations(typeof(T));
            }
        }
    }

    /// <summary>
    /// An array of objects is one annotation, although several annotations are stored the same way.
    /// </summary>
    [Test]
    public async Task ArrayIsOneAnnotation()
    {
        var element = new Paragraph();
        var array = new object[] { "one", "two" };

        element.AddAnnotation(array);

        await Assert.That(element.Annotations<object>()).HasSingleItem();
        await Assert.That(element.Annotation<object[]>()).IsSameReferenceAs(array);
        await Assert.That(element.Annotation<string>()).IsNull();
    }

    [Test]
    public async Task NotCopiedToClones()
    {
        var element = new Paragraph();
        element.AddAnnotation("one");

        await Assert.That(((Paragraph)element.CloneNode(true)).Annotation<string>()).IsNull();
        Assert.ThrowsExactly<ArgumentNullException>(() => element.AddAnnotation(null));
    }

    [Test]
    public async Task OnParts()
    {
        using var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var part = document.AddMainDocumentPart();

        part.AddAnnotation("part");
        document.AddAnnotation("document");

        await Assert.That(part.Annotation<string>()).IsEqualTo("part");
        await Assert.That(part.Annotation(typeof(string))).IsEqualTo("part");
        await Assert.That(part.Annotations<string>()).IsEquivalentTo(["part"]);
        await Assert.That(part.Annotations(typeof(string))).IsEquivalentTo(new object[] { "part" });
        await Assert.That(document.Annotation<string>()).IsEqualTo("document");

        part.RemoveAnnotations<string>();
        document.RemoveAnnotations(typeof(string));

        await Assert.That(part.Annotation<string>()).IsNull();
        await Assert.That(document.Annotation<string>()).IsNull();
    }
}
