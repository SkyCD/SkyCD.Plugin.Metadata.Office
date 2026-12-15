using System;
using System.IO;
using System.Text;
using System.Threading;
using OfficeIMO;
using OfficeIMO.Word;
using SkyCD.Plugin.Metadata.Office.Models;

namespace SkyCD.Plugin.Metadata.Office.Parsing;

/// <summary>
/// Reads a Word package through the reading library, which locates the metadata parts by their relationships.
/// </summary>
internal static class OfficeWordReader
{
    public static OfficeMetadata Read(
        byte[] data,
        OfficePluginOptions options,
        string? extension,
        CancellationToken cancellationToken) =>
        OfficeProtection.Read(OfficeContainers.Ooxml,
            () => ReadOpened(data, options, extension, cancellationToken));

    private static OfficeMetadata ReadOpened(
        byte[] data,
        OfficePluginOptions options,
        string? extension,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        using var stream = new MemoryStream(data, writable: false);
        using var document = WordDocument.Load(stream, OfficeLoadBounds.Word(options));

        var metadata = new OfficeMetadata
        {
            Container = OfficeContainers.Ooxml,
            DocumentType = OfficeFamilyResolver.DocumentType(OfficeFamily.Word),
            IsTemplate = OfficeFamilyResolver.IsTemplate(extension) || IsTemplateKind(document),
            FormatProfile = document.SourceFormat.ToString().ToLowerInvariant()
        };

        OfficePackageCore.Apply(metadata, () => document.OpenXmlDocument?.CoreFilePropertiesPart);
        OfficePackageExtended.Apply(metadata, () => document.OpenXmlDocument?.ExtendedFilePropertiesPart);
        metadata.TextExcerpt = ReadTextExcerpt(document, cancellationToken);
        return metadata;
    }

    private static string ReadTextExcerpt(WordDocument document, CancellationToken cancellationToken)
    {
        const int maxCharacters = 4096;
        var excerpt = new StringBuilder();
        foreach (var paragraph in document.Paragraphs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var text = paragraph.Text.AsSpan().Trim();
            if (text.IsEmpty) continue;

            if (excerpt.Length > 0) excerpt.Append(' ');
            var length = Math.Min(text.Length, maxCharacters - excerpt.Length);
            if (length < text.Length && length > 0 && char.IsHighSurrogate(text[length - 1])) length--;
            excerpt.Append(text[..length]);
            if (length < text.Length || excerpt.Length == maxCharacters) break;
        }

        return excerpt.ToString();
    }

    private static bool IsTemplateKind(WordDocument document) =>
        OfficeGuard.Try(() => document.SourceFormatDescriptor) is { DocumentKind: OfficeDocumentKind.Template };
}
