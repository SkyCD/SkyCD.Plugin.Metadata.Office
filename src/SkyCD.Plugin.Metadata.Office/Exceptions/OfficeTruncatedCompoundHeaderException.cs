namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeTruncatedCompoundHeaderException()
    : OfficeDecodeException("the compound document header is truncated");
