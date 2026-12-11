using System;

namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeDocumentParseException(Exception innerException)
    : OfficeDecodeException("the document structure could not be parsed", innerException);
