using System.Buffers.Binary;

namespace ComComTag.Core;

/// <summary>
/// Works out how long an MP3 is. TagLib# ignores the "Info" header that LAME writes and guesses from the first frame's
/// bitrate, which can be more than 10% out. This uses the frame count in the header, or counts the frames if there isn't one.
/// </summary>
public static class Mp3Length
{
    private static readonly int[] V1L3 = [0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320, 0];
    private static readonly int[] V2L3 = [0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160, 0];
    private static readonly int[] Rates = [44100, 48000, 32000, 0];

    private readonly record struct Frame(int Size, int Samples, int Rate, int SideInfo);

    /// <summary>Zero if there's no MP3 audio in the file.</summary>
    public static TimeSpan Measure(string path)
    {
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 16);
        long pos = SkipId3(file);
        byte[] head = new byte[4];
        double seconds = 0;
        bool first = true;
        int lost = 0;
        while (Read(file, pos, head) == 4)
        {
            if (Parse(head) is not { } f || (first && !FollowedByAnother(file, pos + f.Size)))
            {
                // Junk between frames, or tags at the end. Look a little further, then give up.
                if (++lost > 1 << 16) break;
                pos++;
                continue;
            }
            lost = 0;
            if (first)
            {
                first = false;
                if (HeaderFrameCount(file, pos, f) is { } count) return TimeSpan.FromSeconds((double)count * f.Samples / f.Rate);
            }
            seconds += (double)f.Samples / f.Rate;
            pos += f.Size;
        }
        return TimeSpan.FromSeconds(seconds);
    }

    private static Frame? Parse(ReadOnlySpan<byte> h)
    {
        if (h[0] != 0xFF || (h[1] & 0xE0) != 0xE0) return null;
        int version = (h[1] >> 3) & 3, layer = (h[1] >> 1) & 3; // version: 0 = 2.5, 2 = 2, 3 = 1; layer: 1 = III
        if (version == 1 || layer != 1) return null;
        bool v1 = version == 3;
        int kbps = (v1 ? V1L3 : V2L3)[h[2] >> 4], rate = Rates[(h[2] >> 2) & 3] >> (v1 ? 0 : version == 2 ? 1 : 2);
        if (kbps == 0 || rate == 0) return null;
        int samples = v1 ? 1152 : 576;
        bool mono = h[3] >> 6 == 3;
        return new Frame(samples / 8 * kbps * 1000 / rate + ((h[2] >> 1) & 1), samples, rate, v1 ? (mono ? 17 : 32) : (mono ? 9 : 17));
    }

    private static bool FollowedByAnother(FileStream file, long pos)
    {
        byte[] h = new byte[4];
        return Read(file, pos, h) < 4 || Parse(h) is not null;
    }

    private static uint? HeaderFrameCount(FileStream file, long pos, Frame f)
    {
        byte[] b = new byte[12];
        if (Read(file, pos + 4 + f.SideInfo, b) == 12 && (b.AsSpan(0, 4).SequenceEqual("Xing"u8) || b.AsSpan(0, 4).SequenceEqual("Info"u8)) && (b[7] & 1) != 0
            && BinaryPrimitives.ReadUInt32BigEndian(b.AsSpan(8)) is > 0 and var xing) return xing;
        byte[] v = new byte[18];
        if (Read(file, pos + 36, v) == 18 && v.AsSpan(0, 4).SequenceEqual("VBRI"u8)
            && BinaryPrimitives.ReadUInt32BigEndian(v.AsSpan(14)) is > 0 and var vbri) return vbri;
        return null;
    }

    private static long SkipId3(FileStream file)
    {
        long pos = 0;
        byte[] h = new byte[10];
        while (Read(file, pos, h) == 10 && h.AsSpan(0, 3).SequenceEqual("ID3"u8))
            pos += 10 + ((h[6] & 0x7F) << 21 | (h[7] & 0x7F) << 14 | (h[8] & 0x7F) << 7 | (h[9] & 0x7F)) + ((h[5] & 0x10) != 0 ? 10 : 0);
        return pos;
    }

    private static int Read(FileStream file, long pos, byte[] into)
    {
        if (pos >= file.Length) return 0;
        if (file.Position != pos) file.Position = pos; // FileStream keeps its buffer for short hops
        return file.ReadAtLeast(into, into.Length, throwOnEndOfStream: false);
    }
}
