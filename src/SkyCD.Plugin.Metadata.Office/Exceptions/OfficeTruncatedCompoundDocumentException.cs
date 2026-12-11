namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeTruncatedCompoundDocumentException()
    : OfficeDecodeException("the compound document is truncated");
