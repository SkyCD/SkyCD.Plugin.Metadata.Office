namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeTruncatedNamedCompoundChainException(string name)
    : OfficeDecodeException($"the compound document {name} chain is truncated");
