namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeMissingOfficeDocumentStreamException()
    : OfficeDecodeException("the compound document does not contain a Microsoft Office document stream");
