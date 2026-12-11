namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeUnsupportedCompoundSectorSizeException()
    : OfficeDecodeException("the compound document declares an unsupported sector size");
