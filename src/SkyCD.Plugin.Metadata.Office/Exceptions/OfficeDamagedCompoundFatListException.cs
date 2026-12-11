namespace SkyCD.Plugin.Metadata.Office.Exceptions;

public sealed class OfficeDamagedCompoundFatListException()
    : OfficeDecodeException("the compound document FAT sector list is damaged");
