using System;

namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficePackageReadException(Exception innerException)
    : OfficeDecodeException("the package structure could not be read", innerException);
