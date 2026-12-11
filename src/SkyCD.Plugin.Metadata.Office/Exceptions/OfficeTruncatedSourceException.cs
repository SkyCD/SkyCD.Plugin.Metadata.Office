using System;

namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeTruncatedSourceException(Exception innerException)
    : OfficeDecodeException("the source ended before its reported length", innerException);
