using System.Net;
using ComComTag.Core;

namespace ComComTag.Tests;

public class InstagramTests
{
    [Theory]
    [InlineData("https://www.instagram.com/p/Dcon0V8m71n/", "Dcon0V8m71n")]
    [InlineData("instagram.com/some.one/reel/Dcon0V8m71n?igsh=abc", "Dcon0V8m71n")]
    [InlineData(" Dcon0V8m71n ", "Dcon0V8m71n")]
    [InlineData("..", null)]
    [InlineData("https://evil.example/p/../../x", null)]
    [InlineData("https://notinstagram.com/p/Dcon0V8m71n/", null)]
    [InlineData("https://www.instagram.com/someone/", null)]
    [InlineData("", null)]
    public void Links(string text, string? code) => Assert.Equal(code, InstagramArtwork.PostCode(text));

    private const string Post = """
        {"data":{"items":[{"image_versions2":{"candidates":[{"url":"https://a.cdninstagram.com/first-small.jpg","width":100}]},
        "carousel_media":[
          {"image_versions2":{"candidates":[{"url":"https://a.cdninstagram.com/1s.jpg","width":320},{"url":"https:\/\/a.cdninstagram.com\/1.jpg?x=1\u0026y=2","width":1440}]}},
          {"image_versions2":{"candidates":[{"url":"https://evil.example/2.jpg","width":1440}]}},
          {"image_versions2":{"candidates":[{"url":"https://b.fbcdn.net/3.webp","width":1440}]}}]}]}}
        """;

    [Fact]
    public void PicksTheLargestOfEachSlideInOrderFromTrustedServersOnly() =>
        Assert.Equal(["https://a.cdninstagram.com/1.jpg?x=1&y=2", "https://b.fbcdn.net/3.webp"], InstagramArtwork.PicturesInPost(Post).Select(u => u.AbsoluteUri));

    [Fact]
    public void ReadsTheOtherReplyFormat()
    {
        Assert.Equal(["https://a.fbcdn.net/1.jpg", "https://a.fbcdn.net/2.jpg"], InstagramArtwork.PicturesInPost("""
            {"data":{"media":{"display_url":"https://a.fbcdn.net/1.jpg","edge_sidecar_to_children":{"edges":[
              {"node":{"display_url":"https://a.fbcdn.net/1.jpg"}},{"node":{"display_url":"https://a.fbcdn.net/2.jpg"}}]}}}}
            """).Select(u => u.AbsoluteUri));
        Assert.Single(InstagramArtwork.PicturesInPost("""{"data":{"media":{"display_url":"https://a.fbcdn.net/1.jpg"}}}"""));
    }

    [Fact]
    public async Task FallsBackToTheMainPicture()
    {
        using var t = new TestFiles();
        var web = new Fake(r => r.RequestUri!.AbsolutePath switch
        {
            "/graphql/query" => new(HttpStatusCode.Unauthorized),
            "/api/v1/oembed/" => new(HttpStatusCode.OK) { Content = new StringContent("""{"thumbnail_url":"https://a.cdninstagram.com/m.jpg"}""") },
            "/m.jpg" => new(HttpStatusCode.OK) { Content = new ByteArrayContent([1, 2]) { Headers = { ContentType = new("image/jpeg") } } },
            _ => new(HttpStatusCode.OK),
        });
        var r = await new InstagramArtwork(web).DownloadAsync("https://www.instagram.com/p/Dcon0V8m71n/", t.Folder);
        Assert.False(r.Complete);
        Assert.Equal([Path.Combine(t.Folder, "Dcon0V8m71n", "slide_01.jpg")], r.Files);
        await Assert.ThrowsAsync<ArtworkException>(() => new InstagramArtwork(new Fake(_ => new(HttpStatusCode.NotFound))).DownloadAsync("Dcon0V8m71n", t.Folder));
    }

    private class Fake(Func<HttpRequestMessage, HttpResponseMessage> reply) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage r, CancellationToken c) => Task.FromResult(reply(r));
    }
}
