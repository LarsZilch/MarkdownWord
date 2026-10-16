using System.Buffers.Binary;

namespace MarkdownWord.Core.Docx;

/// <summary>Reads pixel size and resolution from common image headers without decoding.</summary>
internal readonly record struct ImageInfo(int Width, int Height, double DpiX, double DpiY, string ContentType, string Extension)
{
    public static ImageInfo? TryRead(byte[] d)
    {
        try
        {
            if (d.Length > 24 && d[0] == 0x89 && d[1] == 'P' && d[2] == 'N' && d[3] == 'G')
                return ReadPng(d);
            if (d.Length > 4 && d[0] == 0xFF && d[1] == 0xD8)
                return ReadJpeg(d);
            if (d.Length > 10 && d[0] == 'G' && d[1] == 'I' && d[2] == 'F')
                return new ImageInfo(BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan(6)), BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan(8)), 96, 96, "image/gif", "gif");
            if (d.Length > 26 && d[0] == 'B' && d[1] == 'M')
            {
                int w = BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(18));
                int h = Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(22)));
                return new ImageInfo(w, h, 96, 96, "image/bmp", "bmp");
            }
        }
        catch (ArgumentOutOfRangeException)
        {
        }
        return null;
    }

    private static ImageInfo ReadPng(byte[] d)
    {
        int w = BinaryPrimitives.ReadInt32BigEndian(d.AsSpan(16));
        int h = BinaryPrimitives.ReadInt32BigEndian(d.AsSpan(20));
        double dx = 96, dy = 96;
        int pos = 8;
        while (pos + 12 <= d.Length)
        {
            int len = BinaryPrimitives.ReadInt32BigEndian(d.AsSpan(pos));
            string type = System.Text.Encoding.ASCII.GetString(d, pos + 4, 4);
            if (type == "pHYs" && len >= 9 && d[pos + 16] == 1)
            {
                // pixels per meter
                dx = BinaryPrimitives.ReadUInt32BigEndian(d.AsSpan(pos + 8)) * 0.0254;
                dy = BinaryPrimitives.ReadUInt32BigEndian(d.AsSpan(pos + 12)) * 0.0254;
            }
            if (type == "IDAT" || type == "IEND" || len < 0)
                break;
            pos += 12 + len;
        }
        return new ImageInfo(w, h, Sane(dx), Sane(dy), "image/png", "png");
    }

    private static ImageInfo? ReadJpeg(byte[] d)
    {
        double dx = 96, dy = 96;
        int pos = 2;
        while (pos + 4 < d.Length)
        {
            if (d[pos] != 0xFF) { pos++; continue; }
            byte marker = d[pos + 1];
            if (marker == 0xFF) { pos++; continue; }
            int len = BinaryPrimitives.ReadUInt16BigEndian(d.AsSpan(pos + 2));
            if (marker == 0xE0 && len >= 14 && d[pos + 4] == 'J' && d[pos + 5] == 'F' && d[pos + 6] == 'I' && d[pos + 7] == 'F')
            {
                byte units = d[pos + 11];
                int x = BinaryPrimitives.ReadUInt16BigEndian(d.AsSpan(pos + 12));
                int y = BinaryPrimitives.ReadUInt16BigEndian(d.AsSpan(pos + 14));
                if (units == 1) { dx = x; dy = y; }
                else if (units == 2) { dx = x * 2.54; dy = y * 2.54; }
            }
            bool isSof = marker is >= 0xC0 and <= 0xCF && marker != 0xC4 && marker != 0xC8 && marker != 0xCC;
            if (isSof)
            {
                int h = BinaryPrimitives.ReadUInt16BigEndian(d.AsSpan(pos + 5));
                int w = BinaryPrimitives.ReadUInt16BigEndian(d.AsSpan(pos + 7));
                return new ImageInfo(w, h, Sane(dx), Sane(dy), "image/jpeg", "jpg");
            }
            pos += 2 + len;
        }
        return null;
    }

    private static double Sane(double dpi) => dpi is < 30 or > 2400 ? 96 : dpi;

    public static string ExtensionForContentType(string contentType) => contentType.ToLowerInvariant() switch
    {
        "image/png" => "png",
        "image/jpeg" or "image/jpg" => "jpg",
        "image/gif" => "gif",
        "image/bmp" => "bmp",
        "image/tiff" => "tif",
        "image/svg+xml" => "svg",
        "image/x-emf" or "image/emf" => "emf",
        "image/x-wmf" or "image/wmf" => "wmf",
        _ => "bin",
    };
}
