namespace MiniExcelLib.OpenXml.Tests.Helpers;

/// <summary>
/// Reads how every entry of a zip file was compressed, straight from the central directory,
/// because <see cref="ZipArchiveEntry"/> does not expose the compression method or level.
/// </summary>
internal static class ZipEntryCompression
{
    private const uint EndOfCentralDirectorySignature = 0x06054b50;
    private const uint CentralDirectoryHeaderSignature = 0x02014b50;

    // Bits 1 and 2 of the general purpose flag carry the deflate level (normal, maximum, fast, super fast).
    private const ushort DeflateLevelBits = 0x0006;

    /// <param name="Method">The compression method: 0 is stored, 8 is deflate.</param>
    /// <param name="LevelBits">The deflate level bits of the general purpose flag.</param>
    internal readonly record struct Info(ushort Method, ushort LevelBits);

    public static Dictionary<string, Info> Read(byte[] zip)
    {
        var eocd = -1;
        for (var i = zip.Length - 22; i >= 0; i--)
        {
            if (BitConverter.ToUInt32(zip, i) == EndOfCentralDirectorySignature)
            {
                eocd = i;
                break;
            }
        }
        Assert.True(eocd >= 0, "The end of central directory record was not found");

        var entryCount = BitConverter.ToUInt16(zip, eocd + 10);
        var offset = (int)BitConverter.ToUInt32(zip, eocd + 16);

        var entries = new Dictionary<string, Info>();
        for (var n = 0; n < entryCount; n++)
        {
            Assert.Equal(CentralDirectoryHeaderSignature, BitConverter.ToUInt32(zip, offset));

            var flags = BitConverter.ToUInt16(zip, offset + 8);
            var method = BitConverter.ToUInt16(zip, offset + 10);
            var nameLength = BitConverter.ToUInt16(zip, offset + 28);
            var extraLength = BitConverter.ToUInt16(zip, offset + 30);
            var commentLength = BitConverter.ToUInt16(zip, offset + 32);
            var name = Encoding.UTF8.GetString(zip, offset + 46, nameLength);

            entries.Add(name, new Info(method, (ushort)(flags & DeflateLevelBits)));
            offset += 46 + nameLength + extraLength + commentLength;
        }

        return entries;
    }

    /// <summary>
    /// What System.IO.Compression itself writes for <paramref name="level"/> on the runtime running the tests.
    /// The level is only recorded from .NET 9 on, so on .NET 8 Fastest and Optimal look the same here.
    /// </summary>
    public static Info Probe(CompressionLevel level)
    {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            using var entryStream = archive.CreateEntry("probe.txt", level).Open();
            var content = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("<c r=\"A1\"><v>Hello World</v></c>", 4096)));
            entryStream.Write(content, 0, content.Length);
        }

        return Read(stream.ToArray()).Values.Single();
    }

    /// <summary>
    /// Fails, listing the entries, if any entry of <paramref name="zip"/> was not compressed the way <paramref name="expected"/> is.
    /// </summary>
    public static void AssertAllCompressedAs(byte[] zip, CompressionLevel expected)
        => AssertCompressedAs(zip, _ => expected);

    /// <summary>
    /// Fails, listing the entries, if any entry of <paramref name="zip"/> was not compressed the way
    /// <paramref name="expectedLevelOf"/> says for its name.
    /// </summary>
    public static void AssertCompressedAs(byte[] zip, Func<string, CompressionLevel> expectedLevelOf)
    {
        var probes = new Dictionary<CompressionLevel, Info>();
        var mismatches = new List<string>();
        foreach (var (name, actual) in Read(zip))
        {
            var level = expectedLevelOf(name);
            if (!probes.TryGetValue(level, out var expected))
                probes[level] = expected = Probe(level);

            if (actual != expected)
                mismatches.Add($"{name}: method {actual.Method}, level bits {actual.LevelBits}, expected {level} (method {expected.Method}, level bits {expected.LevelBits})");
        }

        Assert.True(mismatches.Count == 0,
            $"Some entries were not compressed at the expected level:{Environment.NewLine}{string.Join(Environment.NewLine, mismatches)}");
    }
}
