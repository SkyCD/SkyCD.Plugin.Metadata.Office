namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeInvalidCompoundFatCountException()
    : OfficeDecodeException("the compound document declares more FAT sectors than it contains");
