namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeMissingCompoundRootException()
    : OfficeDecodeException("the compound document has no root entry");
