using System.Buffers.Binary;
using System.IO;
using System.Numerics;

namespace ExcelTurboRunner.Core.Parser;

/// <summary>[MS-OVBA] §2.4.1.3.1–5. 输入从容器签名开始，不含模块的 PerformanceCache。</summary>
public static class MsOvbaDecompressor
{
    private const int ChunkSize = 4096;

    public static byte[] Decompress(ReadOnlySpan<byte> data, int maxOutputBytes = 128 * 1024 * 1024)
        => Decode(data, maxOutputBytes, false);

    internal static byte[] DecompressOffice(ReadOnlySpan<byte> data, int maxOutputBytes)
        => Decode(data, maxOutputBytes, true);

    private static byte[] Decode(ReadOnlySpan<byte> data, int maxOutputBytes, bool allowPadding)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(maxOutputBytes);
        if (data.Length < 2 || data[0] != 1)
            throw new InvalidDataException("Invalid or empty MS-OVBA container.");

        using var output = new MemoryStream();
        Span<byte> chunk = stackalloc byte[ChunkSize];
        data = data[1..];
        while (!data.IsEmpty)
        {
            if (!BinaryPrimitives.TryReadUInt16LittleEndian(data, out ushort header) || (header & 0x7000) != 0x3000)
                throw new InvalidDataException("Invalid MS-OVBA chunk header.");
            int size = (header & 0xFFF) + 3;
            bool compressed = (header & 0x8000) != 0;
            if (size > data.Length || (!compressed && size != ChunkSize + 2))
                throw new InvalidDataException("Invalid MS-OVBA chunk size.");

            ReadOnlySpan<byte> payload = data[2..size];
            data = data[size..];
            int length = compressed ? Expand(payload, chunk, allowPadding) : ChunkSize;
            if (!data.IsEmpty && length != ChunkSize)
                throw new InvalidDataException("Only the final MS-OVBA chunk may be short.");
            if (length > maxOutputBytes - output.Length)
                throw new InvalidDataException("MS-OVBA output exceeds the configured limit.");
            output.Write(compressed ? chunk[..length] : payload);
        }
        return output.ToArray();
    }

    private static int Expand(ReadOnlySpan<byte> input, Span<byte> output, bool allowPadding)
    {
        int written = 0;
        for (int i = 0; i < input.Length;)
        {
            byte flags = input[i++];
            // 部分 Office 流在最后一组恰有 8 个 token 时仍预留了下组的零标志字节。
            if (allowPadding && written > 0 && i == input.Length && flags == 0)
                break;
            if (i == input.Length)
                throw new InvalidDataException($"Empty MS-OVBA token sequence (flag {flags:X2}, output {written}).");
            for (int bit = 0; bit < 8 && i < input.Length; bit++)
            {
                if (written == ChunkSize)
                    throw new InvalidDataException("MS-OVBA chunk overflow.");
                if ((flags & (1 << bit)) == 0)
                {
                    output[written++] = input[i++];
                    continue;
                }

                if (written == 0 || !BinaryPrimitives.TryReadUInt16LittleEndian(input[i..], out ushort token))
                    throw new InvalidDataException("Invalid MS-OVBA copy token.");
                i += 2;
                // Offset 位宽为 max(4, ceil(log2(written)))，恰好 16 字节时仍为 4 位。
                int lengthBits = 16 - Math.Max(4, BitOperations.Log2((uint)(written - 1)) + 1);
                int distance = (token >> lengthBits) + 1;
                int count = (token & ((1 << lengthBits) - 1)) + 3;
                if (distance > written || count > ChunkSize - written)
                    throw new InvalidDataException("MS-OVBA copy crosses a chunk boundary.");
                // 源和目的可以重叠。后续字节允许引用本次刚写出的字节。
                for (int end = written + count; written < end; written++)
                    output[written] = output[written - distance];
            }
        }
        return written;
    }

    /// <summary>可独立调用。任一已知向量失败时抛出异常，Release 构建同样执行。</summary>
    public static void SelfTest()
    {
        byte[] abc = [1, 5, 0xB0, 8, 65, 66, 67, 3, 0x20];
        byte[] mixed = [1, 0xFF, 0x3F, .. new byte[ChunkSize], .. abc.AsSpan(1)];
        if (!Decompress(abc).AsSpan().SequenceEqual("ABCABCABC"u8) ||
            !Decompress(mixed).AsSpan(ChunkSize).SequenceEqual("ABCABCABC"u8))
            throw new InvalidOperationException("MS-OVBA literal, raw or overlapping copy test failed.");

        foreach (byte[] invalid in new byte[][] { [0], [1, 0, 0], [1, 1, 0xB0, 1, 0],
                     [1, 3, 0xB0, 2, 65, 0, 0x10], [1, 3, 0xB0, 2, 65, 0xFF, 0x0F] })
        {
            try { Decompress(invalid); }
            catch (InvalidDataException) { continue; }
            throw new InvalidOperationException("MS-OVBA accepted malformed data.");
        }
    }
}
