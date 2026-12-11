namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeDamagedNamedCompoundChainException(string name)
    : OfficeDecodeException($"the compound document {name} chain is damaged");
