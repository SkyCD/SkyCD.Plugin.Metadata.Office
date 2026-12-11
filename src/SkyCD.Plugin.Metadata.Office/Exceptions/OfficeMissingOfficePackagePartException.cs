namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeMissingOfficePackagePartException()
    : OfficeDecodeException("the package holds no Word, Excel, PowerPoint or Visio document part");
