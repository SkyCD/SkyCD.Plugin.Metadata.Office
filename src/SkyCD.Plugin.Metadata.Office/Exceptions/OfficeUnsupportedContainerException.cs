namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeUnsupportedContainerException()
    : OfficeDecodeException("the source is neither an OOXML package, an Office compound document nor a OneNote, Access or Project file");
