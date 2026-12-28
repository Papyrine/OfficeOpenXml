using C = OfficeOpenXml.Drawing.Charts;
using D = OfficeOpenXml.Drawing;
using P = OfficeOpenXml.Presentation;
using S = OfficeOpenXml.Spreadsheet;
using V = OfficeOpenXml.Vml;
using W = OfficeOpenXml.Wordprocessing;
using X14 = OfficeOpenXml.Office2010.Excel;

namespace OfficeOpenXml.Tests.Validation.Semantic;

/// <summary>
/// Checks each kind of semantic rule through elements that use it.
/// </summary>
public class SemanticRuleTests
{
    readonly OpenXmlValidator validator = new(FileFormatVersions.Office2010);
    readonly ValidationLog log = new();

    [Test]
    public async Task AttributeOnlyAllowedWithValuesOfAnother()
    {
        // One allowed value
        Validate(new S.WebPublishItem
        {
            Id = 1,
            DivId = "a",
            DestinationFile = "a",
            SourceType = S.WebSourceValues.Range,
            SourceRef = "A1"
        });
        Validate(new S.WebPublishItem
        {
            Id = 1,
            DivId = "a",
            DestinationFile = "a",
            SourceType = S.WebSourceValues.Sheet,
            SourceRef = "A1"
        });
        Validate(new S.WebPublishItem
        {
            Id = 1,
            DivId = "a",
            DestinationFile = "a",
            SourceType = S.WebSourceValues.Sheet
        });

        // Several allowed values
        Validate(new X14.ConditionalFormattingRule
        {
            Type = S.ConditionalFormatValues.EndsWith,
            Text = "a"
        });
        Validate(new X14.ConditionalFormattingRule
        {
            Type = S.ConditionalFormatValues.Expression,
            Text = "a"
        });
        Validate(new X14.ConditionalFormattingRule
        {
            Text = "a"
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributeNotAllowedWithValuesOfAnother()
    {
        // One value
        Validate(new S.TableColumn
        {
            Id = 1,
            Name = "a",
            TotalsRowLabel = "a",
            TotalsRowFunction = S.TotalsRowFunctionValues.Sum
        });
        Validate(new S.TableColumn
        {
            Id = 1,
            Name = "a",
            TotalsRowLabel = "a",
            TotalsRowFunction = S.TotalsRowFunctionValues.Custom
        });
        Validate(new S.TableColumn
        {
            Id = 1,
            Name = "a",
            TotalsRowLabel = "a"
        });

        // Several values
        Validate(new X14.SortCondition
        {
            Reference = "A1",
            FormatId = 1,
            SortBy = S.SortByValues.CellColor
        });
        Validate(new X14.SortCondition
        {
            Reference = "A1",
            FormatId = 1,
            SortBy = S.SortByValues.Icon
        });
        Validate(new X14.SortCondition
        {
            Reference = "A1",
            FormatId = 1,
            SortBy = S.SortByValues.Value
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributeValuesLimitedByAnother()
    {
        // Several allowed values
        Validate(new W.CompatibilitySetting
        {
            Name = W.CompatSettingNameValues.CompatibilityMode,
            Uri = "a",
            Val = "15"
        });
        Validate(new W.CompatibilitySetting
        {
            Name = W.CompatSettingNameValues.CompatibilityMode,
            Uri = "a",
            Val = "13"
        });
        Validate(new W.CompatibilitySetting
        {
            Name = W.CompatSettingNameValues.EnableOpenTypeFeatures,
            Uri = "a",
            Val = "13"
        });
        Validate(new W.CompatibilitySetting
        {
            Uri = "a",
            Val = "13"
        });

        // Several values of the other attribute
        Validate(PivotFormat(S.RuleValues.All, S.ScopeValues.Data));
        Validate(PivotFormat(S.RuleValues.Row, S.ScopeValues.Data));
        Validate(PivotFormat(S.RuleValues.Row, S.ScopeValues.Field));

        // Booleans are written as 0 and 1 unless they're read as something else
        Validate(Undo(false, true));
        Validate(Undo(
            new()
            {
                InnerText = "false"
            },
            new()
            {
                InnerText = "true"
            }));
        Validate(Undo(true, true));

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributeNotGreaterThanAnother()
    {
        // May be equal
        Validate(new P.SlideRange
        {
            Start = 1,
            End = 2
        });
        Validate(new P.SlideRange
        {
            Start = 2,
            End = 2
        });
        Validate(new P.SlideRange
        {
            Start = 3,
            End = 2
        });

        // Has to be less
        Validate(new S.RangeProperties
        {
            StartNumber = 1,
            EndNum = 1.5
        });
        Validate(new S.RangeProperties
        {
            StartNumber = 1.5,
            EndNum = 1.5
        });
        Validate(new S.RangeProperties
        {
            StartNumber = -2,
            EndNum = -1
        });
        Validate(new S.RangeProperties
        {
            StartNumber = -1,
            EndNum = -2
        });

        // Nothing to compare
        Validate(new S.RangeProperties
        {
            StartNumber = 1
        });
        Validate(new S.RangeProperties
        {
            EndNum = 1
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributeRange()
    {
        Validate(new D.TableCell
        {
            GridSpan = 1
        });
        Validate(new D.TableCell
        {
            GridSpan = 0
        });

        // The maximum isn't allowed
        Validate(new C.PageMargins
        {
            Left = 1,
            Right = 1,
            Top = 1,
            Header = 1,
            Footer = 1,
            Bottom = 48.9
        });
        Validate(new C.PageMargins
        {
            Left = 1,
            Right = 1,
            Top = 1,
            Header = 1,
            Footer = 1,
            Bottom = 49
        });

        // Negative numbers and exponents
        Validate(new C.PageMargins
        {
            Left = 1,
            Right = 1,
            Top = 1,
            Header = 1,
            Footer = 1,
            Bottom = -1
        });
        Validate(new C.PageMargins
        {
            Left = 1,
            Right = 1,
            Top = 1,
            Header = 1,
            Footer = 1,
            Bottom = new()
            {
                InnerText = "4.8E1"
            }
        });
        Validate(new C.PageMargins
        {
            Left = 1,
            Right = 1,
            Top = 1,
            Header = 1,
            Footer = 1,
            Bottom = new()
            {
                InnerText = "4.9E1"
            }
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributePattern()
    {
        Validate(new W.DecimalSymbol
        {
            Val = "."
        });
        Validate(new W.DecimalSymbol
        {
            Val = ".."
        });
        Validate(new V.Office.Extrusion
        {
            Edge = "169093pt"
        });
        Validate(new V.Office.Extrusion
        {
            Edge = "169094pt"
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributeLength()
    {
        Validate(new X14.SlicerStyles
        {
            DefaultSlicerStyle = "a"
        });
        Validate(new X14.SlicerStyles
        {
            DefaultSlicerStyle = string.Empty
        });
        Validate(new X14.SlicerStyles
        {
            DefaultSlicerStyle = new string('a', 255)
        });
        Validate(new X14.SlicerStyles
        {
            DefaultSlicerStyle = new string('a', 256)
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributeValueSet()
    {
        // Only these values
        Validate(new V.Office.Callout
        {
            Type = "oneSegment"
        });
        Validate(new V.Office.Callout
        {
            Type = "fiveSegment"
        });

        // Anything but these values
        Validate(new C.CrossesAt
        {
            Val = 1
        });
        Validate(new C.CrossesAt
        {
            Val = double.NaN
        });

        await Verify(log.ToString());
    }

    [Test]
    public async Task AttributesThatExcludeEachOther()
    {
        Validate(new S.TabColor
        {
            Auto = true
        });
        Validate(new S.TabColor
        {
            Auto = true,
            Indexed = 1
        });
        Validate(new S.TabColor
        {
            Auto = true,
            Indexed = 1,
            Rgb = "FF000000",
            Theme = 1
        });
        Validate(new S.TabColor
        {
            Theme = 1,
            Tint = 0.5
        });

        // Read from XML, so the attributes only have their text
        Validate(new S.SheetProperties("""<x:sheetPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:tabColor indexed="1" theme="1" /></x:sheetPr>""").TabColor!);
        Validate(new S.SheetProperties("""<x:sheetPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:tabColor theme="1" /></x:sheetPr>""").TabColor!);

        await Verify(log.ToString());
    }

    [Test]
    public async Task RulesForOtherVersionsAreIgnored()
    {
        var setting = new W.CompatibilitySetting
        {
            Name = W.CompatSettingNameValues.CompatibilityMode,
            Uri = "a",
            Val = "13"
        };

        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2007).Validate(setting).Where(_ => _.ErrorType == ValidationErrorType.Semantic)).IsEmpty();
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2010).Validate(setting).Where(_ => _.ErrorType == ValidationErrorType.Semantic)).HasSingleItem();
    }

    /// <summary>
    /// Cells refer to formats by their index in the styles part.
    /// </summary>
    [Test]
    public async Task IndexOfElementInAnotherPart()
    {
        using var document = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        var sheet = workbook.AddNewPart<WorksheetPart>("sheet");
        workbook.Workbook = new(new S.Sheets(
            new S.Sheet
            {
                Name = "Sheet",
                SheetId = 1,
                Id = "sheet"
            }));
        sheet.Worksheet = new(new S.SheetData(new S.Row(
            new S.Cell
            {
                CellReference = "A1",
                StyleIndex = 0
            },
            new S.Cell
            {
                CellReference = "B1",
                StyleIndex = 1
            },
            new S.Cell
            {
                CellReference = "C1",
                StyleIndex = 2
            })));

        // No styles part
        log.Validate(validator, document);

        workbook.AddNewPart<WorkbookStylesPart>("styles").Stylesheet = new(
            new S.Fonts(new S.Font()),
            new S.Fills(new S.Fill()),
            new S.Borders(new S.Border()),
            new S.CellFormats(
                new S.CellFormat(),
                new S.CellFormat
                {
                    BorderId = 0
                }));

        log.Validate(validator, document);

        // Only borders count, although there are other elements in the part
        workbook.WorkbookStylesPart!.Stylesheet!.CellFormats!.AppendChild(new S.CellFormat
        {
            BorderId = 1
        });

        log.Validate(validator, document);

        await Verify(log.ToString());
    }

    /// <summary>
    /// A part that several others refer to is only looked for once, and again by the next validation.
    /// </summary>
    [Test]
    public async Task ReferencesFromSeveralParts()
    {
        using var document = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        workbook.Workbook = new(new S.Sheets());

        for (var number = 1u; number <= 3; number++)
        {
            var id = $"sheet{number}";
            var sheet = workbook.AddNewPart<WorksheetPart>(id);
            workbook.Workbook.Sheets!.AppendChild(new S.Sheet
            {
                Name = id,
                SheetId = number,
                Id = id
            });
            sheet.Worksheet = new(new S.SheetData(new S.Row(
                new S.Cell
                {
                    CellReference = "A1",
                    StyleIndex = number - 1
                })));
        }

        workbook.AddNewPart<WorkbookStylesPart>("styles").Stylesheet = new(
            new S.Fonts(new S.Font()),
            new S.Fills(new S.Fill()),
            new S.Borders(new S.Border()),
            new S.CellFormats(new S.CellFormat(), new S.CellFormat()));

        var missing = validator.Validate(document)
            .Where(_ => _.Id == "Sem_MissingIndexedElement")
            .ToList();

        await Assert.That(missing.Select(_ => _.Part!.Uri.ToString())).IsEquivalentTo(["/xl/worksheets/sheet3.xml"]);
        await Assert.That(missing[0].RelatedPart).IsSameReferenceAs(workbook.WorkbookStylesPart);

        // Another validation looks for the part again
        workbook.DeletePart(workbook.WorkbookStylesPart!);
        missing = validator.Validate(document)
            .Where(_ => _.Id == "Sem_MissingIndexedElement")
            .ToList();

        await Assert.That(missing.Count).IsEqualTo(3);
        await Assert.That(missing.All(_ => _.RelatedPart is null)).IsTrue();
    }

    /// <summary>
    /// Metadata indexes start at 1, and refer to the blocks in the list for cells or for values.
    /// </summary>
    [Test]
    public async Task IndexOfMetadata()
    {
        using var document = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        var sheet = workbook.AddNewPart<WorksheetPart>("sheet");
        workbook.Workbook = new(new S.Sheets(
            new S.Sheet
            {
                Name = "Sheet",
                SheetId = 1,
                Id = "sheet"
            }));
        workbook.AddNewPart<CellMetadataPart>("metadata").Metadata = new(
            new S.CellMetadata(CreateBlock(), CreateBlock())
            {
                Count = 2
            },
            new S.ValueMetadata(CreateBlock())
            {
                Count = 1
            });
        workbook.AddNewPart<WorkbookStylesPart>("styles").Stylesheet = new(
            new S.CellFormats(new S.CellFormat(), new S.CellFormat()));

        sheet.Worksheet = new(new S.SheetData(new S.Row(
            new S.Cell
            {
                CellReference = "A1",
                CellMetaIndex = 2,
                ValueMetaIndex = 1
            },
            new S.Cell
            {
                CellReference = "B1",
                CellMetaIndex = 3,
                ValueMetaIndex = 2
            })));

        // The old version of a cell, in the log of a shared workbook
        var headers = workbook.AddNewPart<WorkbookRevisionHeaderPart>("headers");
        headers.Headers = new()
        {
            Guid = "{00000000-0000-0000-0000-000000000001}"
        };
        headers.AddNewPart<WorkbookRevisionLogPart>("log").Revisions = new(
            CreateChange(1, new()
            {
                CellReference = "A1",
                StyleIndex = 1,
                CellMetaIndex = 2,
                ValueMetaIndex = 1
            }),
            CreateChange(2, new()
            {
                CellReference = "A1",
                StyleIndex = 2,
                CellMetaIndex = 3,
                ValueMetaIndex = 2
            }));

        log.Validate(validator, document);

        await Verify(log.ToString());

        static S.MetadataBlock CreateBlock() =>
            new(
                new S.MetadataRecord
                {
                    TypeIndex = 0,
                    Val = 0
                });

        static S.RevisionCellChange CreateChange(uint id, S.OldCell oldCell) =>
            new(
                oldCell,
                new S.NewCell
                {
                    CellReference = "A1"
                })
            {
                RevisionId = id,
                SheetId = 1
            };
    }

    /// <summary>
    /// Comment markers refer to comments by the ID in the comments part, and headers to a part by its relationship.
    /// </summary>
    [Test]
    public async Task ReferencesToOtherParts()
    {
        using var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var main = document.AddMainDocumentPart();
        main.AddNewPart<WordprocessingCommentsPart>("comments").Comments = new(
            new W.Comment
            {
                Id = "1",
                Author = "a"
            });
        main.AddNewPart<HeaderPart>("header").Header = new(new W.Paragraph());
        main.AddNewPart<FooterPart>("footer").Footer = new(new W.Paragraph());
        main.AddExternalRelationship("urn:other", new("http://localhost/"), "external");
        main.Document = new(new W.Body(
            new W.Paragraph(
                new W.CommentRangeStart
                {
                    Id = "1"
                },
                new W.CommentRangeStart
                {
                    Id = "2"
                }),
            new W.SectionProperties(
                new W.HeaderReference
                {
                    Type = W.HeaderFooterValues.Default,
                    Id = "header"
                },
                new W.HeaderReference
                {
                    Type = W.HeaderFooterValues.Even,
                    Id = "footer"
                },
                new W.HeaderReference
                {
                    Type = W.HeaderFooterValues.First,
                    Id = "external"
                },
                new W.FooterReference
                {
                    Type = W.HeaderFooterValues.Default,
                    Id = "missing"
                })));

        log.Validate(validator, document);

        await Verify(log.ToString());
    }

    static S.ConditionalFormat PivotFormat(S.RuleValues type, S.ScopeValues scope) =>
        new(new S.PivotAreas(new S.PivotArea()))
        {
            Priority = 1,
            Type = type,
            Scope = scope
        };

    static S.Undo Undo(BooleanValue reference3D, BooleanValue definedNameFormula) =>
        new()
        {
            Index = 1,
            Expression = S.FormulaExpressionValues.Reference,
            DeletedRange = "A1",
            Reference3D = reference3D,
            DefinedNameFormula = definedNameFormula
        };

    void Validate(OpenXmlElement element) => log.Validate(validator, element);
}
