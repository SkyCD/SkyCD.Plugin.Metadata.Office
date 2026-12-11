namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeMissingCompoundDirectoryException()
    : OfficeDecodeException("the compound document has no directory entries");
