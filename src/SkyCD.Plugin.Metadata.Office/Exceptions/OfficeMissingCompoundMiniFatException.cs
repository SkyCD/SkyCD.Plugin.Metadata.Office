namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeMissingCompoundMiniFatException()
    : OfficeDecodeException("the compound document has no mini FAT");
