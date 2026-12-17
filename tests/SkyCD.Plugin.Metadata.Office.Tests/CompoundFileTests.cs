using System;
using System.Buffers.Binary;
using SkyCD.Plugin.Metadata.Office.Exceptions;
using SkyCD.Plugin.Metadata.Office.Parsing;
using Xunit;

namespace SkyCD.Plugin.Metadata.Office.Tests;

public class CompoundFileTests
{
    private static readonly byte[] Signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    [Fact]
    public void SourceWithoutSignature_IsRejected()
    {
        Assert.Throws<OfficeInvalidCompoundSignatureException>(() => CompoundFile.Open("plain text"u8.ToArray()));
    }

    [Fact]
    public void SignatureWithoutHeader_IsRejectedAsTruncated()
    {
        Assert.Throws<OfficeTruncatedCompoundHeaderException>(() => CompoundFile.Open(Signature));
    }

    [Fact]
    public void HeaderBeforeTheDocumentEnds_IsRejectedAsTruncated()
    {
        var data = OfficeFixtures.LegacyWord();

        Assert.Throws<OfficeTruncatedCompoundDocumentException>(
            () => CompoundFile.Open(data.AsSpan(0, 700).ToArray()));
    }

    [Fact]
    public void UnsupportedSectorShift_IsRejectedBeforeOpening()
    {
        var data = OfficeFixtures.LegacyWord();
        BinaryPrimitives.WriteUInt16LittleEndian(data.AsSpan(30), 10);

        Assert.Throws<OfficeUnsupportedCompoundSectorSizeException>(() => CompoundFile.Open(data));
    }

    [Fact]
    public void Version4SectorSizeLargerThanTheFile_IsRejectedAsTruncated()
    {
        var data = OfficeFixtures.LegacyWord();
        BinaryPrimitives.WriteUInt16LittleEndian(data.AsSpan(30), 12);

        Assert.Throws<OfficeTruncatedCompoundDocumentException>(() => CompoundFile.Open(data));
    }

    [Fact]
    public void FatSectorCountBeyondTheFile_IsRejected()
    {
        var data = OfficeFixtures.LegacyWord();
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(44), 10_000);

        Assert.Throws<OfficeInvalidCompoundFatCountException>(() => CompoundFile.Open(data));
    }

    [Fact]
    public void DifatSectorCountBeyondTheFile_IsRejected()
    {
        var data = OfficeFixtures.LegacyWord();
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(72), 10_000);

        Assert.Throws<OfficeInvalidCompoundDifatCountException>(() => CompoundFile.Open(data));
    }

    [Fact]
    public void MissingDirectorySector_IsRejectedBeforeOpening()
    {
        var data = OfficeFixtures.LegacyWord();
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(48), 0xFFFFFFFE);

        Assert.Throws<OfficeMissingCompoundDirectoryException>(() => CompoundFile.Open(data));
    }

    [Fact]
    public void DirectorySectorOutsideTheFile_IsReportedAsDamaged()
    {
        var data = OfficeFixtures.DamageDirectory(OfficeFixtures.LegacyWord());

        Assert.Throws<OfficeDamagedNamedCompoundChainException>(() => CompoundFile.Open(data));
    }

    [Fact]
    public void MissingNamedStreams_AreReportedAsAbsent()
    {
        using var compound = CompoundFile.Open(OfficeFixtures.LegacyWord(OfficeFixtures.FullSummary()));

        Assert.True(compound.ContainsStream(OfficeFixtures.SummaryStream));
        Assert.False(compound.ContainsStream("Missing"));
        Assert.False(compound.TryReadStream("Missing", 1024, out var stream));
        Assert.Empty(stream);
    }

    [Fact]
    public void RegularStreamSpanningSeveralSectors_IsReadWhole()
    {
        using var compound = CompoundFile.Open(OfficeFixtures.LargeLegacyWord());

        Assert.True(compound.TryReadStream("WordDocument", 4096, out var stream));
        Assert.Equal(4096, stream.Length);
    }

    [Fact]
    public void RegularStreamLargerThanTheBound_IsRefusedWithoutReading()
    {
        using var compound = CompoundFile.Open(OfficeFixtures.LargeLegacyWord());

        Assert.False(compound.TryReadStream("WordDocument", 1024, out var stream));
        Assert.Empty(stream);
    }

    [Fact]
    public void DeclaredStreamSizeBeyondTheBound_IsRefusedWithoutAllocation()
    {
        var data = OfficeFixtures.SetSummaryDeclaredSize(
            OfficeFixtures.LegacyWord(OfficeFixtures.FullSummary()), 0x4000_0000);
        using var compound = CompoundFile.Open(data);

        Assert.False(compound.TryReadStream(OfficeFixtures.SummaryStream, 4 * 1024 * 1024, out var stream));
        Assert.Empty(stream);
    }

    [Fact]
    public void StreamPrefix_ReadsOnlyTheRequestedBytesAndReportsTheLength()
    {
        using var compound = CompoundFile.Open(OfficeFixtures.LargeLegacyWord());

        Assert.True(compound.TryReadStreamPrefix("WordDocument", 16, out var prefix, out var length));
        Assert.Equal(16, prefix.Length);
        Assert.Equal(4096, length);
    }

    [Fact]
    public void RegularFatChainCycle_IsReportedAsDamaged()
    {
        var data = OfficeFixtures.CycleRegularStreamChain(OfficeFixtures.LargeLegacyWord());
        using var compound = CompoundFile.Open(data);

        Assert.Throws<OfficeDamagedCompoundStreamChainException>(
            () => compound.TryReadStream("WordDocument", 4096, out _));
    }

    [Fact]
    public void RegularFatChainEndingEarly_IsReportedAsDamaged()
    {
        var data = OfficeFixtures.TruncateRegularStreamChain(OfficeFixtures.LargeLegacyWord());
        using var compound = CompoundFile.Open(data);

        Assert.Throws<OfficeDamagedCompoundStreamChainException>(
            () => compound.TryReadStream("WordDocument", 4096, out _));
    }

    [Fact]
    public void MiniFatChainCycle_IsReportedAsDamaged()
    {
        var data = OfficeFixtures.CycleSummaryMiniChain(OfficeFixtures.LegacyWord(OfficeFixtures.FullSummary()));
        using var compound = CompoundFile.Open(data);

        Assert.Throws<OfficeDamagedCompoundMiniStreamChainException>(
            () => compound.TryReadStream(OfficeFixtures.SummaryStream, 1024 * 1024, out _));
    }

    [Fact]
    public void MiniFatChainEndingEarly_IsReportedAsDamaged()
    {
        var data = OfficeFixtures.TruncateSummaryMiniChain(OfficeFixtures.LegacyWord(OfficeFixtures.FullSummary()));
        using var compound = CompoundFile.Open(data);

        Assert.Throws<OfficeDamagedCompoundMiniStreamChainException>(
            () => compound.TryReadStream(OfficeFixtures.SummaryStream, 1024 * 1024, out _));
    }
}
