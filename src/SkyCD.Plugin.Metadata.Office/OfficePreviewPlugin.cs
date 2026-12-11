using SkyCD.SDK.Capabilities.Properties;
using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using SkyCD.SDK.Capabilities.Media;
using SkyCD.Plugin.Metadata.Office.Models;
using SkyCD.Plugin.Metadata.Office.Parsing;

namespace SkyCD.Plugin.Metadata.Office;

/// <summary>
/// Publishes the thumbnail a Microsoft Office document embeds for browsing and Quick Look.
/// </summary>
/// <remarks>
/// The thumbnail is already stored inside the document, so the capability copies those bytes instead of
/// rendering anything. An OOXML package carries it as <c>docProps/thumbnail.jpeg</c>; a legacy compound document
/// carries a bitmap in its summary property set. A document without a usable picture, an encrypted package and
/// an unreadable part all return an empty artifact list, which the host records as an explicit "no preview",
/// so the metadata capability's result is never put at risk by the preview.
/// </remarks>
public sealed class OfficePreviewPlugin : IMetadataGatherer
{
    public string SourceId => OutputSchemaId;
    public string DisplayName => "Office Preview";
    public MetadataGatheringScope Scopes => MetadataGatheringScope.File;
    public bool IsSupported(MetadataTarget target, MetadataGatheringInput input,
        IDictionary<string, object> properties) => input.FileName is not null;

    Task<MetadataGatheringResult> IMetadataGatherer.GatherAsync(MetadataTarget target,
        IDictionary<string, object> properties, CancellationToken cancellationToken) =>
        Task.FromResult(MetadataGatheringResult.Skip(SourceId));

    private readonly OfficePluginOptions options;

    public OfficePreviewPlugin()
        : this(OfficePluginOptions.Default)
    {
    }

    public OfficePreviewPlugin(OfficePluginOptions options)
    {
        this.options = options ?? throw new ArgumentNullException(nameof(options));
    }

    public string OutputSchemaId => OfficeSchema.PreviewSchemaId;
    public int OutputSchemaVersion => OfficeSchema.PreviewSchemaVersion;
    public IReadOnlyList<string> OutputPropertyKeys => OfficeSchema.PreviewPropertyKeys;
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

        var data = await OfficeSourceReader.ReadSourceAsync(input, properties, options.MaxSourceBytes, cancellationToken)
            .ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        input.Progress?.Report(new MediaProgress(0.5));

        var thumbnail = OfficeThumbnailReader.Read(
            data, OfficeFamilyResolver.Normalize(input.FileExtension), options, cancellationToken);
        input.Progress?.Report(new MediaProgress(1));

        if (thumbnail is null)
            return MetadataGatheringResult.Skip(SourceId);

        properties[KnownPropertyKeys.Thumbnail] = new MediaPreviewArtifact(thumbnail.ContentType, thumbnail.Data);
        return MetadataGatheringResult.Success(SourceId);
    }
}
