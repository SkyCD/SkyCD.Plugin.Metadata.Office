using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using SkyCD.SDK.Capabilities.Media;
using SkyCD.Plugin.Metadata.Office.Exceptions;
using SkyCD.Plugin.Metadata.Office.Models;
using SkyCD.Plugin.Metadata.Office.Parsing;

namespace SkyCD.Plugin.Metadata.Office;

/// <summary>
/// Extracts document metadata from Microsoft Office documents without altering or decrypting them.
/// </summary>
/// <remarks>
/// OOXML packages (.docx, .xlsx, .pptx and their macro-enabled and template variants) publish the standard
/// <c>docProps</c> parts, while legacy compound documents publish the OLE summary property sets. The plugin
/// holds bytes through the host's bounded source, never a path, so nothing in a document can make it open
/// another file. A field the document does not carry is omitted rather than published as an empty string or
/// zero, which keeps "unknown" distinguishable from "none". An encrypted OOXML package is identified and
/// reported, never decrypted, and no credential is requested, guessed or stored.
/// </remarks>
public sealed class OfficeMetadataPlugin : IMetadataGatherer
{
    public string SourceId => OutputSchemaId;
    public string DisplayName => "Office Metadata";
    public MetadataGatheringScope Scopes => MetadataGatheringScope.File;
    public bool IsSupported(MetadataTarget target, MetadataGatheringInput input,
        IDictionary<string, object> properties) => input.FileName is not null;

    Task<MetadataGatheringResult> IMetadataGatherer.GatherAsync(MetadataTarget target,
        IDictionary<string, object> properties, CancellationToken cancellationToken) =>
        Task.FromResult(MetadataGatheringResult.Skip(SourceId));

    private readonly OfficePluginOptions options;

    public OfficeMetadataPlugin()
        : this(OfficePluginOptions.Default)
    {
    }

    public OfficeMetadataPlugin(OfficePluginOptions options)
    {
        this.options = options ?? throw new ArgumentNullException(nameof(options));
    }

    public string OutputSchemaId => OfficeSchema.MetadataSchemaId;
    public int OutputSchemaVersion => OfficeSchema.MetadataSchemaVersion;
    public IReadOnlyList<string> OutputPropertyKeys => OfficeSchema.MetadataPropertyKeys;
    public IReadOnlyDictionary<string, string>? OutputUnits => null;
    public IReadOnlyList<string> SupportedExtensions => OfficeSchema.Extensions;
    public IReadOnlyList<string> SupportedContentTypes => OfficeSchema.ContentTypes;
    public int GatheringPriority => 0;
    public bool IsOptIn => false;

    public async Task<MetadataGatheringResult> GatherAsync(MetadataTarget target,
        IDictionary<string, object> properties, MetadataGatheringInput input, CancellationToken cancellationToken)
    {
        if (!IsSupported(target, input, properties))
            return MetadataGatheringResult.Skip(SourceId);

        try
        {
            var metadata = await OfficeSourceReader.ReadAllAsync(input, properties, options, cancellationToken)
                .ConfigureAwait(false);
            input.Progress?.Report(new MediaProgress(0.8));

            cancellationToken.ThrowIfCancellationRequested();
            WriteProperties(properties, metadata);
            input.Progress?.Report(new MediaProgress(1));
            return MetadataGatheringResult.Success(SourceId);
        }
        catch (Exception exception) when (exception is OfficeDecodeException
                                              or OfficeSourceTooLargeException
                                              or OperationCanceledException)
        {
            throw;
        }
        catch (Exception exception)
        {
            throw new OfficeDocumentParseException(exception);
        }
    }

    private static void WriteProperties(IDictionary<string, object> properties, OfficeMetadata metadata)
    {
        properties[OfficeSchema.Container] = metadata.Container;

        AddText(properties, OfficeSchema.DocumentType, metadata.DocumentType);
        if (metadata.IsEncrypted)
        {
            properties[OfficeSchema.IsEncrypted] = true;
            AddText(properties, OfficeSchema.ProtectionReason, metadata.ProtectionReason);
        }

        if (metadata.IsTemplate)
        {
            properties[OfficeSchema.IsTemplate] = true;
        }

        AddText(properties, OfficeSchema.Title, metadata.Title);
        AddText(properties, OfficeSchema.Subject, metadata.Subject);
        AddText(properties, OfficeSchema.Author, metadata.Author);
        AddText(properties, OfficeSchema.Keywords, metadata.Keywords);
        AddText(properties, OfficeSchema.Comments, metadata.Comments);
        AddText(properties, OfficeSchema.Category, metadata.Category);
        AddText(properties, OfficeSchema.ContentStatus, metadata.ContentStatus);
        AddText(properties, OfficeSchema.Template, metadata.Template);
        AddText(properties, OfficeSchema.LastSavedBy, metadata.LastSavedBy);
        AddText(properties, OfficeSchema.RevisionNumber, metadata.RevisionNumber);
        AddText(properties, OfficeSchema.Language, metadata.Language);
        AddText(properties, OfficeSchema.ApplicationName, metadata.ApplicationName);
        AddText(properties, OfficeSchema.ApplicationVersion, metadata.ApplicationVersion);
        AddText(properties, OfficeSchema.Company, metadata.Company);
        AddText(properties, OfficeSchema.Manager, metadata.Manager);

        AddTimestamp(properties, OfficeSchema.CreatedAt, metadata.CreatedAt);
        AddTimestamp(properties, OfficeSchema.ModifiedAt, metadata.ModifiedAt);
        AddTimestamp(properties, OfficeSchema.LastPrintedAt, metadata.LastPrintedAt);

        AddPositiveInteger(properties, OfficeSchema.PageCount, metadata.PageCount);
        AddPositiveInteger(properties, OfficeSchema.WordCount, metadata.WordCount);
        AddPositiveInteger(properties, OfficeSchema.CharacterCount, metadata.CharacterCount);
        AddPositiveInteger(properties, OfficeSchema.SlideCount, metadata.SlideCount);
        AddPositiveInteger(properties, OfficeSchema.SheetCount, metadata.SheetCount);
        AddPositiveInteger(properties, OfficeSchema.SectionCount, metadata.SectionCount);
        AddPositiveInteger(properties, OfficeSchema.TableCount, metadata.TableCount);
        AddPositiveInteger(properties, OfficeSchema.QueryCount, metadata.QueryCount);
        AddPositiveInteger(properties, OfficeSchema.TaskCount, metadata.TaskCount);
        AddPositiveInteger(properties, OfficeSchema.TopLevelTaskCount, metadata.TopLevelTaskCount);

        AddTimestamp(properties, OfficeSchema.PlanStartAt, metadata.PlanStartAt);
        AddTimestamp(properties, OfficeSchema.PlanFinishAt, metadata.PlanFinishAt);

        AddText(properties, OfficeSchema.PageTitles, metadata.PageTitles);
        AddText(properties, OfficeSchema.FormatProfile, metadata.FormatProfile);

    }

    private static void AddText(IDictionary<string, object> properties, string key, string? text)
    {
        if (!string.IsNullOrWhiteSpace(text))
        {
            properties[key] = text;
        }
    }

    private static void AddTimestamp(IDictionary<string, object> properties, string key, DateTimeOffset? timestamp)
    {
        if (timestamp is { } value)
        {
            properties[key] = value;
        }
    }

    private static void AddPositiveInteger(IDictionary<string, object> properties, string key, long? number)
    {
        if (number is > 0)
        {
            properties[key] = number.Value;
        }
    }
}
