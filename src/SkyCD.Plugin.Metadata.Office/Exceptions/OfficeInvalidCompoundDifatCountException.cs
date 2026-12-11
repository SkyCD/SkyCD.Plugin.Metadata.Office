namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeInvalidCompoundDifatCountException()
    : OfficeDecodeException("the compound document declares more DIFAT sectors than it contains");
