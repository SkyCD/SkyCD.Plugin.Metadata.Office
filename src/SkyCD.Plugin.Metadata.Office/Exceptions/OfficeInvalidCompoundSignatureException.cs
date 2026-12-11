namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeInvalidCompoundSignatureException()
    : OfficeDecodeException("the source is not a compound file");
