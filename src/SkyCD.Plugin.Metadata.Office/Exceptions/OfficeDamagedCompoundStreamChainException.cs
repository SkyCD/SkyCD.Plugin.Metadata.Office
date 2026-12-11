namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeDamagedCompoundStreamChainException()
    : OfficeDecodeException("the compound document stream chain is damaged");
