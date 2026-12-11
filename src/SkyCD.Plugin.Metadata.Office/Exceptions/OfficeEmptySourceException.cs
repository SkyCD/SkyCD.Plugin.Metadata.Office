namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeEmptySourceException()
    : OfficeDecodeException("the source is empty");
