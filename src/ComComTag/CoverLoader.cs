using System.IO;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ComComTag.Core;

namespace ComComTag;

/// <summary>Turns any picture Windows can open into a cover that players can show.</summary>
public static class CoverLoader
{
    private const int MaxSide = 2000, MaxBytes = 5_000_000;
    public static readonly string[] Extensions = [".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".heic", ".avif"];

    /// <summary>JPEG and PNG files are kept as they are unless they're huge. Anything else becomes a JPEG.</summary>
    /// <exception cref="IOException">The file can't be read, or isn't a picture.</exception>
    public static CoverImage FromFile(string path)
    {
        byte[] data = File.ReadAllBytes(path);
        BitmapSource image = Decode(data);
        string? type = data is [0xFF, 0xD8, 0xFF, ..] ? "image/jpeg" : data is [0x89, 0x50, 0x4E, 0x47, ..] ? "image/png" : null;
        return type is not null && data.Length <= MaxBytes && Math.Max(image.PixelWidth, image.PixelHeight) <= MaxSide ? new(data, type) : FromBitmap(image);
    }

    public static CoverImage FromBitmap(BitmapSource image)
    {
        double scale = Math.Min(1, (double)MaxSide / Math.Max(image.PixelWidth, image.PixelHeight));
        if (scale < 1) image = new TransformedBitmap(image, new ScaleTransform(scale, scale));
        // JPEG has no transparency, so put it on white rather than letting it turn black
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            var area = new System.Windows.Rect(0, 0, image.PixelWidth, image.PixelHeight);
            dc.DrawRectangle(Brushes.White, null, area);
            dc.DrawImage(image, area);
        }
        var flat = new RenderTargetBitmap(image.PixelWidth, image.PixelHeight, 96, 96, PixelFormats.Pbgra32);
        flat.Render(visual);
        var encoder = new JpegBitmapEncoder { QualityLevel = 92 };
        encoder.Frames.Add(BitmapFrame.Create(flat));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return new(ms.ToArray(), "image/jpeg");
    }

    public static BitmapSource Decode(byte[] data, int width = 0)
    {
        try
        {
            var b = new BitmapImage();
            b.BeginInit();
            b.CacheOption = BitmapCacheOption.OnLoad;
            b.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
            if (width > 0) b.DecodePixelWidth = width;
            b.StreamSource = new MemoryStream(data);
            b.EndInit();
            b.Freeze();
            return b;
        }
        catch (Exception e) when (e is NotSupportedException or FileFormatException or ArgumentException or OverflowException or System.Runtime.InteropServices.COMException or InvalidOperationException)
        {
            throw new IOException("Windows can't open that picture.", e);
        }
    }

    public static BitmapSource? TryDecode(byte[] data, int width = 0)
    {
        try { return Decode(data, width); } catch (IOException) { return null; }
    }
}
