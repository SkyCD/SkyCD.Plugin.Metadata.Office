using System.Collections.Generic;
using System;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using SkyCD.SDK.Capabilities.Media;
using SkyCD.Plugin.Metadata.Office.Exceptions;
using SkyCD.Plugin.Metadata.Office.Parsing;
using Xunit;
using SkyCD.Plugin.Metadata.Office.Models;
using SkyCD.TestSupport;

namespace SkyCD.Plugin.Metadata.Office.Tests;

public class OfficeMetadataPluginTests
{
    [Fact]
    public void Descriptor_ClaimsEveryOfficeApplicationAndSchemaVersionTwo()
    {
        var descriptor = new OfficeMetadataPlugin();

        Assert.Contains(".docx", descriptor.SupportedExtensions);
        Assert.Contains(".xlsx", descriptor.SupportedExtensions);
        Assert.Contains(".pptx", descriptor.SupportedExtensions);
        Assert.Contains(".doc", descriptor.SupportedExtensions);
        Assert.Contains(".dot", descriptor.SupportedExtensions);
        Assert.Contains(".xls", descriptor.SupportedExtensions);
        Assert.Contains(".xlt", descriptor.SupportedExtensions);
        Assert.Contains(".ppt", descriptor.SupportedExtensions);
        Assert.Contains(".pot", descriptor.SupportedExtensions);
        Assert.Contains(".pps", descriptor.SupportedExtensions);
        Assert.Contains(".vsdx", descriptor.SupportedExtensions);
        Assert.Contains(".vsd", descriptor.SupportedExtensions);
        Assert.Contains(".one", descriptor.SupportedExtensions);
        Assert.Contains(".onepkg", descriptor.SupportedExtensions);
        Assert.Contains(".mdb", descriptor.SupportedExtensions);
        Assert.Contains(".accdb", descriptor.SupportedExtensions);
        Assert.Contains(".mpp", descriptor.SupportedExtensions);
        Assert.Contains(".mpx", descriptor.SupportedExtensions);
        Assert.Contains("application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            descriptor.SupportedContentTypes);
        Assert.Contains("application/msword", descriptor.SupportedContentTypes);
        Assert.Contains("application/vnd.ms-visio.drawing", descriptor.SupportedContentTypes);
        Assert.Contains("application/onenote", descriptor.SupportedContentTypes);
        Assert.Contains("application/vnd.ms-access", descriptor.SupportedContentTypes);
        Assert.Contains("application/vnd.ms-project", descriptor.SupportedContentTypes);
        Assert.Equal("skycd.office.metadata", descriptor.OutputSchemaId);
        Assert.Equal(2, descriptor.OutputSchemaVersion);
    }

    [Fact]
    public void Descriptor_LeavesInterchangeFormatsToTheirOwners()
    {
        var descriptor = new OfficeMetadataPlugin();

        // These belong to other plugins: .xml and .txt to the XML, plain-text and text-metadata plugins, .msg to
        // Email, .odt to OpenDocument, .wpd to WordPerfect and .pdf to PDF. A plan is not a generic .xml.
        foreach (var foreign in new[] { ".xml", ".txt", ".msg", ".odt", ".ods", ".odp", ".wpd", ".pdf", ".csv" })
        {
            Assert.DoesNotContain(foreign, descriptor.SupportedExtensions);
        }

        foreach (var foreign in new[] { "text/xml", "application/xml", "text/plain", "message/rfc822" })
        {
            Assert.DoesNotContain(foreign, descriptor.SupportedContentTypes);
        }
    }

    [Fact]
    public void Descriptor_ClaimsEachExtensionAndContentTypeOnce()
    {
        var descriptor = new OfficeMetadataPlugin();

        Assert.Equal(descriptor.SupportedExtensions.Distinct(StringComparer.OrdinalIgnoreCase).Count(),
            descriptor.SupportedExtensions.Count);
        Assert.Equal(descriptor.SupportedContentTypes.Distinct(StringComparer.Ordinal).Count(),
            descriptor.SupportedContentTypes.Count);
        Assert.Equal(descriptor.SupportedExtensions, new OfficePreviewPlugin().SupportedExtensions);
    }

    [Fact]
    public void EveryClaimedExtension_ResolvesToAnApplicationFamily()
    {
        foreach (var extension in OfficeSchema.Extensions)
        {
            Assert.NotNull(OfficeFamilyResolver.FromExtension(extension));
        }

        Assert.Null(OfficeFamilyResolver.FromExtension(".xml"));
        Assert.Null(OfficeFamilyResolver.FromExtension(".msg"));
    }

    [Fact]
    public async Task WordPackage_PublishesEveryCoreAndExtendedField()
    {
        var result = await ExtractAsync(OfficeFixtures.Docx(OfficeFixtures.FullCore(), OfficeFixtures.FullApp()));

        Assert.Equal("ooxml", Text(result, OfficeSchema.Container));
        Assert.Equal("word", Text(result, OfficeSchema.DocumentType));
        Assert.Equal("Quarterly Report", Text(result, OfficeSchema.Title));
        Assert.Equal("Figures", Text(result, OfficeSchema.Subject));
        Assert.Equal("A. Writer", Text(result, OfficeSchema.Author));
        Assert.Equal("finance; report", Text(result, OfficeSchema.Keywords));
        Assert.Equal("Reviewed once", Text(result, OfficeSchema.Comments));
        Assert.Equal("Reports", Text(result, OfficeSchema.Category));
        Assert.Equal("Final", Text(result, OfficeSchema.ContentStatus));
        Assert.Equal("Normal.dotm", Text(result, OfficeSchema.Template));
        Assert.Equal("Editor", Text(result, OfficeSchema.LastSavedBy));
        Assert.Equal("3", Text(result, OfficeSchema.RevisionNumber));
        Assert.Equal("en-GB", Text(result, OfficeSchema.Language));
        Assert.Equal("Microsoft Office Word", Text(result, OfficeSchema.ApplicationName));
        Assert.Equal("16.0000", Text(result, OfficeSchema.ApplicationVersion));
        Assert.Equal("SkyCD Ltd", Text(result, OfficeSchema.Company));
        Assert.Equal("M. Manager", Text(result, OfficeSchema.Manager));

        Assert.Equal(OfficeFixtures.Created, Timestamp(result, OfficeSchema.CreatedAt));
        Assert.Equal(OfficeFixtures.Modified, Timestamp(result, OfficeSchema.ModifiedAt));
        Assert.Equal(OfficeFixtures.LastPrinted, Timestamp(result, OfficeSchema.LastPrintedAt));

        Assert.Equal(5L, Integer(result, OfficeSchema.PageCount));
        Assert.Equal(1234L, Integer(result, OfficeSchema.WordCount));
        Assert.Equal(6789L, Integer(result, OfficeSchema.CharacterCount));
        Assert.Null(Integer(result, OfficeSchema.SlideCount));
        Assert.DoesNotContain(OfficeSchema.IsEncrypted, result.Keys);
    }

    [Fact]
    public async Task WorkbookPackage_IsIdentifiedAsExcelWithItsStatistics()
    {
        var app = OfficeFixtures.App(
            ("Application", "Microsoft Excel"),
            ("Company", "SkyCD Ltd"),
            ("Words", "17"),
            ("Characters", "42"));

        var result = await ExtractAsync(OfficeFixtures.Xlsx(OfficeFixtures.Core(("dc:title", "Budget")), app));

        Assert.Equal("ooxml", Text(result, OfficeSchema.Container));
        Assert.Equal("excel", Text(result, OfficeSchema.DocumentType));
        Assert.Equal("Budget", Text(result, OfficeSchema.Title));
        Assert.Equal("Microsoft Excel", Text(result, OfficeSchema.ApplicationName));
        Assert.Equal(17L, Integer(result, OfficeSchema.WordCount));
        Assert.Equal(42L, Integer(result, OfficeSchema.CharacterCount));
        Assert.DoesNotContain(OfficeSchema.PageCount, result.Keys);
    }

    [Fact]
    public async Task BinaryWorkbookPackage_IsIdentifiedAsExcel()
    {
        var result = await ExtractAsync(OfficeFixtures.Xlsb(null, OfficeFixtures.App(("Application", "Microsoft Excel"))));

        Assert.Equal("excel", Text(result, OfficeSchema.DocumentType));
        Assert.Equal("xlsb", Text(result, OfficeSchema.FormatProfile));
    }

    [Fact]
    public async Task PresentationPackage_ReportsTheSlideCount()
    {
        var result = await ExtractAsync(OfficeFixtures.PptxWithSlides(12));

        Assert.Equal("powerpoint", Text(result, OfficeSchema.DocumentType));
        Assert.Equal("pptx", Text(result, OfficeSchema.FormatProfile));
        Assert.Equal(12L, Integer(result, OfficeSchema.SlideCount));
        Assert.Null(Integer(result, OfficeSchema.PageCount));
    }

    [Fact]
    public async Task DocumentWithoutPropertyValues_PublishesIdentityFieldsOnly()
    {
        var result = await ExtractAsync(OfficeFixtures.Docx());

        Assert.Equal("ooxml", Text(result, OfficeSchema.Container));
        Assert.Equal("word", Text(result, OfficeSchema.DocumentType));
        Assert.Equal("docx", Text(result, OfficeSchema.FormatProfile));
        Assert.DoesNotContain(OfficeSchema.Title, result.Keys);
        Assert.DoesNotContain(OfficeSchema.Author, result.Keys);
    }

    [Fact]
    public async Task CoreElements_AreMatchedByLocalNameRegardlessOfThePrefix()
    {
        // Producers differ on the prefixes they declare for the same part; only the local name carries meaning.
        const string core =
            "<o:coreProperties xmlns:o=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" " +
            "xmlns:x=\"http://purl.org/dc/elements/1.1/\"><x:title>Another prefix</x:title></o:coreProperties>";

        var result = await ExtractAsync(OfficeFixtures.Docx(core, null));

        Assert.Equal("Another prefix", Text(result, OfficeSchema.Title));
    }

    [Fact]
    public async Task EncryptedWrapper_IsReportedWithoutDecrypting()
    {
        var result = await ExtractAsync(OfficeFixtures.EncryptedPackage());

        Assert.Equal("ooxml", Text(result, OfficeSchema.Container));
        Assert.True(Assert.IsType<bool>(result[OfficeSchema.IsEncrypted]));
        Assert.Contains("encrypted", Text(result, OfficeSchema.ProtectionReason), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(OfficeSchema.Title, result.Keys);
        Assert.DoesNotContain(OfficeSchema.DocumentType, result.Keys);
    }

    [Fact]
    public async Task LegacyWordDocument_PublishesBothSummaryStreams()
    {
        var result = await ExtractAsync(OfficeFixtures.LegacyWord(OfficeFixtures.FullSummary()));

        Assert.Equal("ole", Text(result, OfficeSchema.Container));
        Assert.Equal("word", Text(result, OfficeSchema.DocumentType));
        Assert.Equal("Quarterly Report", Text(result, OfficeSchema.Title));
        Assert.Equal("Figures", Text(result, OfficeSchema.Subject));
        Assert.Equal("A. Writer", Text(result, OfficeSchema.Author));
        Assert.Equal("finance; report", Text(result, OfficeSchema.Keywords));
        Assert.Equal("Reviewed once", Text(result, OfficeSchema.Comments));
        Assert.Equal("Normal.dot", Text(result, OfficeSchema.Template));
        Assert.Equal("Editor", Text(result, OfficeSchema.LastSavedBy));
        Assert.Equal("3", Text(result, OfficeSchema.RevisionNumber));
        Assert.Equal("Microsoft Office Word", Text(result, OfficeSchema.ApplicationName));
        Assert.Equal("Reports", Text(result, OfficeSchema.Category));
        Assert.Equal("M. Manager", Text(result, OfficeSchema.Manager));
        Assert.Equal("SkyCD Ltd", Text(result, OfficeSchema.Company));
        Assert.Equal("Final", Text(result, OfficeSchema.ContentStatus));
        Assert.Equal("en-GB", Text(result, OfficeSchema.Language));
        Assert.Equal(OfficeFixtures.Created, Timestamp(result, OfficeSchema.CreatedAt));
        Assert.Equal(OfficeFixtures.Modified, Timestamp(result, OfficeSchema.ModifiedAt));
        Assert.Equal(OfficeFixtures.LastPrinted, Timestamp(result, OfficeSchema.LastPrintedAt));
        Assert.Equal(5L, Integer(result, OfficeSchema.PageCount));
        Assert.Equal(1234L, Integer(result, OfficeSchema.WordCount));
        Assert.Equal(6789L, Integer(result, OfficeSchema.CharacterCount));
    }

    [Theory]
    [InlineData("workbook", "excel")]
    [InlineData("book", "excel")]
    [InlineData("presentation", "powerpoint")]
    public async Task LegacyDocumentStreams_IdentifyTheOfficeApplication(string kind, string expectedType)
    {
        var document = kind switch
        {
            "workbook" => OfficeFixtures.LegacyWorkbook(),
            "book" => OfficeFixtures.LegacyBook(),
            _ => OfficeFixtures.LegacyPresentation()
        };

        var result = await ExtractAsync(document);

        Assert.Equal("ole", Text(result, OfficeSchema.Container));
        Assert.Equal(expectedType, Text(result, OfficeSchema.DocumentType));
    }

    [Fact]
    public async Task LegacyDocumentWithoutSummaryStreams_PublishesContainerAndTypeOnly()
    {
        var result = await ExtractAsync(OfficeFixtures.LegacyWorkbook());

        Assert.Equal(2, result.Count);
        Assert.DoesNotContain(OfficeSchema.Title, result.Keys);
    }

    [Fact]
    public async Task BlankValues_AreOmitted()
    {
        var core = OfficeFixtures.Core(("dc:title", "   "), ("dc:creator", string.Empty));

        var result = await ExtractAsync(OfficeFixtures.Docx(core, null));

        Assert.DoesNotContain(OfficeSchema.Title, result.Keys);
        Assert.DoesNotContain(OfficeSchema.Author, result.Keys);
    }

    [Fact]
    public async Task ZeroAndNegativeStatistics_AreOmitted()
    {
        var app = OfficeFixtures.App(("Pages", "0"), ("Words", "-4"), ("Characters", "not a number"));

        var result = await ExtractAsync(OfficeFixtures.Docx(null, app));

        Assert.DoesNotContain(OfficeSchema.PageCount, result.Keys);
        Assert.DoesNotContain(OfficeSchema.WordCount, result.Keys);
        Assert.DoesNotContain(OfficeSchema.CharacterCount, result.Keys);
    }

    [Fact]
    public async Task WhitespaceInsideAValue_IsCollapsed()
    {
        var core = OfficeFixtures.Core(("dc:title", "Line one\r\nline two\t"));

        var result = await ExtractAsync(OfficeFixtures.Docx(core, null));

        Assert.Equal("Line one line two", Text(result, OfficeSchema.Title));
    }

    [Fact]
    public async Task DamagedCorePart_CostsOnlyTheCoreFields()
    {
        var package = OfficeFixtures.Docx("<cp:coreProperties><dc:title>x</closing>", OfficeFixtures.FullApp());

        var result = await ExtractAsync(package);

        Assert.Null(Text(result, OfficeSchema.Title));
        Assert.Equal("Microsoft Office Word", Text(result, OfficeSchema.ApplicationName));
        Assert.Equal(5L, Integer(result, OfficeSchema.PageCount));
    }

    [Fact]
    public async Task DocumentTypeDeclarations_AreNotExpandedOrResolved()
    {
        const string core =
            "<!DOCTYPE cp:coreProperties [<!ENTITY boom \"expanded\">]>" +
            "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\">" +
            "<dc:title xmlns:dc=\"http://purl.org/dc/elements/1.1/\">&boom;</dc:title></cp:coreProperties>";

        var result = await ExtractAsync(OfficeFixtures.Docx(core, OfficeFixtures.FullApp()));

        Assert.Null(Text(result, OfficeSchema.Title));
        Assert.Equal("Microsoft Office Word", Text(result, OfficeSchema.ApplicationName));
    }

    [Fact]
    public async Task NestedVectorFieldsInTheApplicationPart_AreIgnored()
    {
        const string app =
            "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"" +
            " xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">" +
            "<Application>Microsoft Office Word</Application>" +
            "<HeadingPairs><vt:vector size=\"2\" baseType=\"variant\">" +
            "<vt:variant><vt:lpstr>Title</vt:lpstr></vt:variant>" +
            "<vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>" +
            "<TitlesOfParts><vt:vector size=\"1\" baseType=\"lpstr\"><vt:lpstr>Section</vt:lpstr></vt:vector>" +
            "</TitlesOfParts></Properties>";

        var result = await ExtractAsync(OfficeFixtures.Docx(null, app));

        Assert.Equal("Microsoft Office Word", Text(result, OfficeSchema.ApplicationName));
        Assert.DoesNotContain(OfficeSchema.PageCount, result.Keys);
    }

    [Theory]
    [InlineData("notoffice")]
    [InlineData("empty")]
    [InlineData("damagedpackage")]
    [InlineData("nodocumentpart")]
    [InlineData("damagedcompound")]
    [InlineData("noofficestream")]
    public async Task UnreadableSources_FailWithADecodeError(string kind)
    {
        var document = kind switch
        {
            "notoffice" => "This is not an Office document."u8.ToArray(),
            "empty" => [],
            "damagedpackage" => OfficeFixtures.Truncate(OfficeFixtures.Docx(OfficeFixtures.FullCore()), 100),
            "nodocumentpart" => OfficeFixtures.PackageWithoutDocumentPart(OfficeFixtures.FullCore()),
            "damagedcompound" => OfficeFixtures.DamageDirectory(OfficeFixtures.LegacyWorkbook()),
            _ => OfficeFixtures.CompoundWithoutOfficeStream()
        };

        await Assert.ThrowsAnyAsync<OfficeDecodeException>(() => ExtractAsync(document));
    }

    [Fact]
    public async Task OversizedSource_IsRejectedBeforeAnyByteIsRead()
    {
        var document = OfficeFixtures.Docx();
        var source = new ByteArrayMetadataStream(document);
        var plugin = new OfficeMetadataPlugin(new OfficePluginOptions(maxSourceBytes: document.Length - 1));

        await Assert.ThrowsAsync<OfficeSourceTooLargeException>(() => OfficeMetadataPluginTests.GatherAsync(plugin, ".docx", source, null, CancellationToken.None));

        Assert.Equal(0, source.ChargedBytes);
        Assert.Equal(0, source.ReadCount);
    }

    [Fact]
    public async Task CancelledToken_StopsBeforeReadingTheSource()
    {
        var document = OfficeFixtures.Docx();
        var source = new ByteArrayMetadataStream(document);
        using var cancelled = new CancellationTokenSource();
        await cancelled.CancelAsync();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => OfficeMetadataPluginTests.GatherAsync(new OfficeMetadataPlugin(), ".docx", source, null, cancelled.Token));

        Assert.Equal(0, source.ChargedBytes);
    }

    [Fact]
    public async Task EveryReturnedValue_ConformsToTheDeclaredSchema()
    {
        var result = await ExtractAsync(OfficeFixtures.Docx(OfficeFixtures.FullCore(), OfficeFixtures.FullApp()));

        Assert.NotEmpty(result);
        Assert.All(result.Keys, key => Assert.Contains(key, OfficeSchema.MetadataPropertyKeys));
    }

    [Fact]
    public async Task Extraction_LeavesTheSourceBytesUnchanged()
    {
        var document = OfficeFixtures.Docx(OfficeFixtures.FullCore(), OfficeFixtures.FullApp());
        var before = (byte[])document.Clone();

        await ExtractAsync(document);

        Assert.Equal(before, document);
    }

    [Fact]
    public async Task ReadingChargesTheSourceOnceAndNeverTouchesTheFilesystem()
    {
        var document = OfficeFixtures.LegacyWord(OfficeFixtures.FullSummary());
        var source = new ByteArrayMetadataStream(document);

        await OfficeMetadataPluginTests.GatherAsync(new OfficeMetadataPlugin(), ".docx", source, null, CancellationToken.None);

        Assert.Equal(document.Length, source.ChargedBytes);
        Assert.Equal(1, source.ReadCount);
    }

    [Fact]
    public async Task Progress_IsReportedAndEndsAtCompletion()
    {
        var reports = new CollectingProgress();
        var document = OfficeFixtures.Docx(OfficeFixtures.FullCore(), OfficeFixtures.FullApp());

        await OfficeMetadataPluginTests.GatherAsync(new OfficeMetadataPlugin(), ".docx", new ByteArrayMetadataStream(document), reports, CancellationToken.None);

        Assert.NotEmpty(reports.Values);
        Assert.Equal(1, reports.Values[^1]);
        Assert.All(reports.Values, value => Assert.InRange(value, 0, 1));
    }

    internal static Task<Dictionary<string, object>> ExtractAsync(byte[] document) =>
        OfficeMetadataPluginTests.GatherAsync(new OfficeMetadataPlugin(), ".docx", new ByteArrayMetadataStream(document), null, CancellationToken.None);

    internal static string? Text(Dictionary<string, object> result, string key) =>
        result.GetValueOrDefault(key) as string;

    internal static long? Integer(Dictionary<string, object> result, string key) =>
        result.TryGetValue(key, out var value) ? Convert.ToInt64(value) : null;

    internal static DateTimeOffset? Timestamp(Dictionary<string, object> result, string key) =>
        result.GetValueOrDefault(key) as DateTimeOffset?;

    internal static async Task<Dictionary<string, object>> GatherAsync(IMetadataGatherer gatherer, string extension,
        ByteArrayMetadataStream source, IProgress<MediaProgress>? progress, CancellationToken token)
    {
        using (source)
        using (var input = new MetadataGatheringInput("fixture" + extension, source) { Progress = progress })
        {
            var properties = new Dictionary<string, object>();
            await gatherer.GatherAsync(MetadataTarget.FilePath("fixture" + extension), properties, input, token);
            return properties;
        }
    }

    private sealed class CollectingProgress : IProgress<MediaProgress>
    {
        public System.Collections.Generic.List<double> Values { get; } = [];

        public void Report(MediaProgress value) => Values.Add(value.Fraction);
    }
}
