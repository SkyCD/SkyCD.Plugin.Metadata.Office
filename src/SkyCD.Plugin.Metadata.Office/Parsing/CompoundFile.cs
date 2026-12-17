using System;
using System.IO;
using OpenMcdf;
using SkyCD.Plugin.Metadata.Office.Exceptions;
using OpenMcdfFileFormatException = OpenMcdf.FileFormatException;

namespace SkyCD.Plugin.Metadata.Office.Parsing;

/// <summary>
/// Read-only access to named streams in an OLE2 compound file held in memory.
/// </summary>
/// <remarks>
/// Office documents predating OOXML wrap the document in a compound file. Stream access is delegated to OpenMcdf,
/// an MPL-2.0 package the dependency policy classifies as approved Reciprocal
/// (<c>docs/legal/dependency-policy.md</c>). This adapter validates the header against the bytes actually
/// present, keeps every read inside the caller's byte bound, and maps compound-file and truncation failures to
/// the plugin's decode errors, so a damaged header cannot cause an unbounded walk or allocation.
/// </remarks>
internal sealed class CompoundFile : IDisposable
{
    private const int HeaderBytes = 512;
    private const int MiniStreamCutoff = 4096;

    private const uint FreeSector = 0xFFFFFFFF;
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FatSector = 0xFFFFFFFD;
    private const uint DifatSector = 0xFFFFFFFC;

    private static readonly byte[] Signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    private readonly RootStorage storage;

    private CompoundFile(RootStorage storage) => this.storage = storage;

    public static bool HasSignature(ReadOnlySpan<byte> data) =>
        data.Length >= Signature.Length && data[..Signature.Length].SequenceEqual(Signature);

    public static CompoundFile Open(byte[] data)
    {
        ArgumentNullException.ThrowIfNull(data);

        if (!HasSignature(data))
        {
            throw new OfficeInvalidCompoundSignatureException();
        }

        if (data.Length < HeaderBytes)
        {
            throw new OfficeTruncatedCompoundHeaderException();
        }

        var sectorShift = ReadU16(data, 30);
        if (sectorShift is not (9 or 12))
        {
            throw new OfficeUnsupportedCompoundSectorSizeException();
        }

        var sectorSize = 1 << sectorShift;
        if (data.Length < 2 * sectorSize)
        {
            throw new OfficeTruncatedCompoundDocumentException();
        }

        // The header occupies the first sector even when version 4 uses 4096-byte sectors.
        var sectorCount = (data.Length - sectorSize) / sectorSize;
        if (ReadU32(data, 44) > (uint)sectorCount)
        {
            throw new OfficeInvalidCompoundFatCountException();
        }

        if (ReadU32(data, 72) > (uint)sectorCount)
        {
            throw new OfficeInvalidCompoundDifatCountException();
        }

        var directorySector = ReadU32(data, 48);
        if (directorySector == EndOfChain)
        {
            throw new OfficeMissingCompoundDirectoryException();
        }

        if (directorySector >= (uint)sectorCount)
        {
            throw new OfficeDamagedNamedCompoundChainException("directory");
        }

        // A header reference beyond the complete sectors present means the document is truncated or damaged;
        // OpenMcdf reads the mini FAT lazily, so a one-sector stream could otherwise hide the missing sector.
        var miniFatSector = ReadU32(data, 60);
        if (miniFatSector is not (EndOfChain or FreeSector or FatSector or DifatSector)
            && miniFatSector >= (uint)sectorCount)
        {
            throw new OfficeDamagedNamedCompoundChainException("mini FAT");
        }

        try
        {
            var opened = RootStorage.Open(new MemoryStream(data, writable: false), StorageModeFlags.None);
            return new CompoundFile(opened);
        }
        catch (Exception exception) when (IsCompoundFailure(exception))
        {
            throw CreateChainException("directory", exception);
        }
    }

    /// <summary>Reports whether the compound file has a stream with the given name.</summary>
    public bool ContainsStream(string name) => TryGetStreamInfo(name, out _);

    /// <summary>Reads a whole stream, or returns <see langword="false"/> when it is missing or too large.</summary>
    public bool TryReadStream(string name, long maxBytes, out byte[] stream)
    {
        stream = [];
        if (!TryGetStreamInfo(name, out var size) || size == 0 || size > maxBytes || size > int.MaxValue)
        {
            return false;
        }

        stream = ReadStream(name, size, (int)size);
        return true;
    }

    /// <summary>
    /// Reads the leading bytes of a stream. The full declared length is reported through
    /// <paramref name="length"/> so callers can validate a header without materializing a large stream.
    /// </summary>
    public bool TryReadStreamPrefix(string name, int count, out byte[] prefix, out long length)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(count);

        prefix = [];
        length = 0;
        if (!TryGetStreamInfo(name, out var size))
        {
            return false;
        }

        length = size;
        var take = (int)Math.Min(size, count);
        if (take == 0)
        {
            return true;
        }

        prefix = ReadStream(name, size, take);
        return true;
    }

    public void Dispose() => storage.Dispose();

    private bool TryGetStreamInfo(string name, out long size)
    {
        size = 0;
        try
        {
            if (!storage.TryGetEntryInfo(name, out var info))
            {
                return false;
            }

            if (info.Type is not EntryType.Stream)
            {
                return false;
            }

            size = info.Length;
            return true;
        }
        catch (Exception exception) when (IsCompoundFailure(exception))
        {
            throw CreateChainException("directory", exception);
        }
    }

    private byte[] ReadStream(string name, long declaredSize, int count)
    {
        try
        {
            if (!storage.TryOpenStream(name, out var source))
            {
                throw new OfficeDamagedNamedCompoundChainException(name);
            }

            using (source)
            {
                var result = new byte[count];
                source.ReadExactly(result, 0, count);
                return result;
            }
        }
        catch (Exception exception) when (IsCompoundFailure(exception))
        {
            if (exception is EndOfStreamException)
            {
                throw new OfficeTruncatedNamedCompoundChainException(name);
            }

            throw declaredSize < MiniStreamCutoff
                ? new OfficeDamagedCompoundMiniStreamChainException()
                : new OfficeDamagedCompoundStreamChainException();
        }
    }

    private static OfficeDecodeException CreateChainException(string name, Exception exception) =>
        exception is EndOfStreamException
            ? new OfficeTruncatedNamedCompoundChainException(name)
            : new OfficeDamagedNamedCompoundChainException(name);

    private static bool IsCompoundFailure(Exception exception) =>
        exception is OpenMcdfFileFormatException or IOException or ArgumentOutOfRangeException or OverflowException;

    private static ushort ReadU16(byte[] data, int offset) =>
        (ushort)(data[offset] | (data[offset + 1] << 8));

    private static uint ReadU32(byte[] data, int offset) =>
        (uint)(data[offset] | (data[offset + 1] << 8) | (data[offset + 2] << 16) | (data[offset + 3] << 24));
}
