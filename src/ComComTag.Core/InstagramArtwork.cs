using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ComComTag.Core;

public class ArtworkException(string message) : Exception(message);

/// <param name="Complete">False if Instagram only gave the post's main picture, so there may be others in it.</param>
public record ArtworkResult(IReadOnlyList<string> Files, bool Complete);

/// <summary>Downloads the pictures from a public Instagram post, for use as cover art.</summary>
public partial class InstagramArtwork(HttpMessageHandler? handler = null)
{
    // The web page's own identifiers for "show a post". They change now and then; when they do, only the main picture is found.
    private const string AppId = "936619743392459", DocId = "27128499623469141";
    private const string UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36";
    private const int MaxImageBytes = 30_000_000;

    [GeneratedRegex(@"^(?:https?://)?(?:www\.|m\.)?instagram\.com/(?:[A-Za-z0-9._]+/)?(?:p|reel|reels|tv)/(?<code>[A-Za-z0-9_-]{5,64})(?:[/?#]|$)", RegexOptions.IgnoreCase)]
    private static partial Regex PostLink();
    [GeneratedRegex(@"^[A-Za-z0-9_-]{8,64}$")]
    private static partial Regex BareCode();

    /// <summary>The post's code from a link (or the code itself), or null if it isn't one.</summary>
    public static string? PostCode(string? text)
    {
        text = text?.Trim() ?? "";
        if (PostLink().Match(text) is { Success: true } m) return m.Groups["code"].Value;
        return BareCode().IsMatch(text) ? text : null;
    }

    public async Task<ArtworkResult> DownloadAsync(string link, string folder, CancellationToken cancel = default)
    {
        string code = PostCode(link) ?? throw new ArtworkException("That doesn't look like a link to an Instagram post. It should look like https://www.instagram.com/p/…");
        using var http = new HttpClient(handler ?? new SocketsHttpHandler { CookieContainer = new CookieContainer(), AutomaticDecompression = DecompressionMethods.All }, handler is null)
        {
            Timeout = TimeSpan.FromSeconds(15),
        };
        http.DefaultRequestHeaders.UserAgent.ParseAdd(UserAgent);
        http.DefaultRequestHeaders.AcceptLanguage.ParseAdd("en-GB,en;q=0.9");

        bool complete = true;
        List<Uri> urls = await Attempt(() => AllPicturesAsync(http, code, cancel), cancel);
        if (urls.Count == 0)
        {
            complete = false;
            urls = await Attempt(() => MainPictureAsync(http, code, cancel), cancel);
        }
        if (urls.Count == 0) throw new ArtworkException("Instagram didn't provide any pictures for that post. It may be private or deleted, or Instagram may be limiting requests. You can save the picture from your browser and drag it here instead.");

        string target = Path.Combine(folder, code);
        Directory.CreateDirectory(target);
        var files = new List<string>();
        foreach (Uri url in urls)
        {
            try
            {
                using var response = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancel);
                response.EnsureSuccessStatusCode();
                string type = response.Content.Headers.ContentType?.MediaType ?? "";
                if (!type.StartsWith("image/") || response.Content.Headers.ContentLength > MaxImageBytes) continue;
                string ext = type switch { "image/png" => ".png", "image/webp" => ".webp", "image/heic" => ".heic", "image/avif" => ".avif", _ => ".jpg" };
                string file = Path.Combine(target, $"slide_{files.Count + 1:D2}{ext}");
                await File.WriteAllBytesAsync(file, await response.Content.ReadAsByteArrayAsync(cancel), cancel);
                files.Add(file);
            }
            catch (Exception e) when (IsNetworkProblem(e, cancel)) { complete = false; }
        }
        return files.Count > 0 ? new(files, complete) : throw new ArtworkException("The pictures were found but couldn't be downloaded. Check your connection and try again.");
    }

    private static async Task<List<Uri>> Attempt(Func<Task<List<Uri>>> action, CancellationToken cancel)
    {
        try { return await action(); }
        catch (Exception e) when (IsNetworkProblem(e, cancel) || e is JsonException) { return []; }
    }

    private static bool IsNetworkProblem(Exception e, CancellationToken cancel) =>
        e is HttpRequestException or IOException || (e is OperationCanceledException && !cancel.IsCancellationRequested);

    private static async Task<List<Uri>> AllPicturesAsync(HttpClient http, string code, CancellationToken cancel)
    {
        string token = "";
        using (var home = await http.GetAsync("https://www.instagram.com/", cancel))
            if (home.Headers.TryGetValues("Set-Cookie", out var cookies))
                token = cookies.Select(c => Regex.Match(c, "^csrftoken=([^;]+)")).FirstOrDefault(m => m.Success)?.Groups[1].Value ?? "";

        string variables = JsonSerializer.Serialize(new Dictionary<string, object>
        {
            ["shortcode"] = code, ["__relay_internal__pv__PolarisAIGMMediaWebLabelEnabledrelayprovider"] = false,
        });
        using var request = new HttpRequestMessage(HttpMethod.Post, "https://www.instagram.com/graphql/query")
        {
            Content = new FormUrlEncodedContent(new Dictionary<string, string> { ["doc_id"] = DocId, ["variables"] = variables }),
        };
        request.Headers.Add("X-IG-App-ID", AppId);
        request.Headers.Add("X-FB-Friendly-Name", "PolarisPostRootQuery");
        if (token.Length > 0) request.Headers.Add("X-CSRFToken", token);
        request.Headers.Add("Origin", "https://www.instagram.com");
        request.Headers.Referrer = new Uri($"https://www.instagram.com/p/{code}/");
        using var response = await http.SendAsync(request, cancel);
        response.EnsureSuccessStatusCode();
        return PicturesInPost(await response.Content.ReadAsStringAsync(cancel));
    }

    private static async Task<List<Uri>> MainPictureAsync(HttpClient http, string code, CancellationToken cancel)
    {
        string json = await http.GetStringAsync($"https://www.instagram.com/api/v1/oembed/?url=https://www.instagram.com/p/{code}/", cancel);
        using var doc = JsonDocument.Parse(json);
        return doc.RootElement.ValueKind == JsonValueKind.Object && doc.RootElement.TryGetProperty("thumbnail_url", out var url) && Trusted(url) is { } uri ? [uri] : [];
    }

    /// <summary>The largest version of each picture, in the order they appear in the post.</summary>
    internal static List<Uri> PicturesInPost(string json)
    {
        using var doc = JsonDocument.Parse(json);
        var result = new List<Uri>();
        if (Find(doc.RootElement, "carousel_media", JsonValueKind.Array) is { } slides)
            foreach (var slide in slides.EnumerateArray()) Add(slide);
        if (result.Count == 0) Add(doc.RootElement);
        // Instagram's other reply format: "edge_sidecar_to_children" holds the slides, each with one "display_url"
        if (result.Count == 0)
        {
            if (Find(doc.RootElement, "edge_sidecar_to_children", JsonValueKind.Object) is { } sidecar &&
                sidecar.TryGetProperty("edges", out var edges) && edges.ValueKind == JsonValueKind.Array)
                foreach (var edge in edges.EnumerateArray()) AddDisplayUrl(edge);
            if (result.Count == 0) AddDisplayUrl(doc.RootElement);
        }
        return result;

        void AddDisplayUrl(JsonElement item)
        {
            if (Find(item, "display_url", JsonValueKind.String) is { } url && Trusted(url) is { } uri && !result.Contains(uri)) result.Add(uri);
        }

        void Add(JsonElement item)
        {
            if (Find(item, "image_versions2", JsonValueKind.Object) is not { } versions ||
                !versions.TryGetProperty("candidates", out var list) || list.ValueKind != JsonValueKind.Array) return;
            var best = list.EnumerateArray().Where(c => c.ValueKind == JsonValueKind.Object)
                .OrderByDescending(c => c.TryGetProperty("width", out var w) && w.TryGetInt32(out int n) ? n : 0)
                .Select(c => c.TryGetProperty("url", out var u) ? Trusted(u) : null).FirstOrDefault(u => u is not null);
            if (best is not null && !result.Contains(best)) result.Add(best);
        }
    }

    private static JsonElement? Find(JsonElement e, string name, JsonValueKind kind)
    {
        if (e.ValueKind == JsonValueKind.Object)
        {
            if (e.TryGetProperty(name, out var hit) && hit.ValueKind == kind) return hit;
            foreach (var p in e.EnumerateObject()) if (Find(p.Value, name, kind) is { } found) return found;
        }
        else if (e.ValueKind == JsonValueKind.Array)
            foreach (var item in e.EnumerateArray()) if (Find(item, name, kind) is { } found) return found;
        return null;
    }

    /// <summary>Only ever download from Instagram's own image servers.</summary>
    private static Uri? Trusted(JsonElement url) =>
        url.ValueKind == JsonValueKind.String && Uri.TryCreate(url.GetString(), UriKind.Absolute, out var u) && u.Scheme == "https" &&
        (u.Host.EndsWith(".cdninstagram.com", StringComparison.OrdinalIgnoreCase) || u.Host.EndsWith(".fbcdn.net", StringComparison.OrdinalIgnoreCase)) ? u : null;
}
