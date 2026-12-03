using System.Net;
using System.Text;
using System.Text.Json.Nodes;

namespace AdoLens.Tests;

/// <summary>Markdown comments and the images pasted into comments and descriptions.</summary>
public class CommentImageTests : IDisposable
{
    const string Shot = "11111111-2222-3333-4444-555555555555";
    static readonly byte[] Png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0];

    readonly string dir = Path.Combine(Path.GetTempPath(), $"adolens-comments-{Guid.NewGuid():N}");
    readonly DemoItems items = new();
    readonly List<(string Method, string Url, string Body)> writes = [];
    readonly Lens lens;
    bool commentsFail;

    /// <summary>A markdown comment of more than 800 characters with a pasted screenshot.</summary>
    static string Text => "**Test 1**\n\n![image.png](https://dev.azure.com/contoso/p1/_apis/wit/attachments/" + Shot + "?fileName=shot%20(1).png =500x)\n"
                          + string.Join(' ', Enumerable.Repeat("step", 200)) + "\nlast line";

    static HttpResponseMessage Json(JsonNode body) => new(HttpStatusCode.OK) { Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json") };

    static JsonObject Comment() => new()
    {
        ["id"] = 21, ["format"] = "markdown", ["text"] = Text, ["createdDate"] = "2026-10-02T10:00:00Z",
        ["createdBy"] = new JsonObject { ["id"] = "p-anna", ["displayName"] = "Anna Nowak" },
    };

    public CommentImageTests()
    {
        var fields = (JsonObject)items.Items[1]["fields"]!;
        // A picture pasted from Word is embedded in the text; System.History repeats the latest comment.
        fields["System.Description"] = $"<p>See</p><img width=10 src=\"data:image/png;base64,{Convert.ToBase64String(Png)}\">";
        fields["System.History"] = Text;
        var ado = new FakeAdo().On("/contoso/Demo/_apis/wit/workItems/1/comments", r =>
        {
            if (commentsFail) return new HttpResponseMessage(HttpStatusCode.Forbidden) { Content = new StringContent("{\"message\":\"no access\"}") };
            var body = r.Content?.ReadAsStringAsync().Result ?? "";
            if (r.Method != HttpMethod.Get) lock (writes) writes.Add((r.Method.Method, r.RequestUri!.Query, body));
            if (r.Method == HttpMethod.Delete) return new HttpResponseMessage(HttpStatusCode.NoContent);
            return Json(r.RequestUri!.AbsolutePath.EndsWith("/comments", StringComparison.Ordinal) && r.Method == HttpMethod.Get
                ? new JsonObject { ["comments"] = new JsonArray(Comment()) } : Comment());
        }).On("/contoso/_apis/wit/attachments/", _ => new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Png) })
          .On("/contoso/p1/_apis/wit/attachments/", _ => new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(Png) })
          .On("/contoso/_apis/connectionData", """{"authenticatedUser":{"id":"p-anna","providerDisplayName":"Anna Nowak"}}""");
        items.Routes(new DemoProject().Routes(ado));
        var s = new Settings { DefaultConnection = "contoso" };
        s.Connections["contoso"] = new Connection { Organization = "contoso", Project = "Demo" };
        lens = new Lens(s, "0.0.0", dir, _ => null, _ => "pat", _ => ado.Client());
    }

    public void Dispose()
    {
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
        if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true);
    }

    [Fact]
    public async Task Long_comments_are_cut_only_when_not_asked_for_whole()
    {
        var normal = await WorkQueries.ItemAsync(lens, null, "1", "comments", "normal");
        Assert.DoesNotContain("last line", normal);
        Assert.Contains("include=comment:<id> shows one whole", normal);

        var full = await WorkQueries.ItemAsync(lens, null, "1", "comments", "full");
        Assert.Contains("last line", full);
        Assert.DoesNotContain("= cut", full);

        // One comment: whole, without the item around it; a pasted image as the id ado_attachments takes.
        var one = await WorkQueries.ItemAsync(lens, null, "1", "comment:21", null);
        Assert.Contains("last line", one);
        Assert.Contains($"[image file={Shot}]", one);
        Assert.DoesNotContain("See", one);
    }

    [Fact]
    public async Task Images_in_markdown_comments_and_embedded_in_the_description_are_found()
    {
        var (list, _) = await Attachments.ReadAsync(lens, null, 1, null, null);
        Assert.Contains("Description-1.png", list);
        Assert.Contains("shot (1).png - pasted in comment 21 by Anna Nowak 2026-10-02", list);
        Assert.DoesNotContain("History", list);
        Assert.Equal(2, (await Attachments.ReadAsync(lens, null, 1, "all", null)).Images.Count);

        // By id and by address, as a comment names them - but never another organization's (the PAT is for this one).
        Assert.Single((await Attachments.ReadAsync(lens, null, 1, Shot, null)).Images);
        Assert.Single((await Attachments.ReadAsync(lens, null, 1, $"https://dev.azure.com/contoso/p1/_apis/wit/attachments/{Shot}?fileName=a.png", null)).Images);
        await Assert.ThrowsAsync<ArgumentException>(() => Attachments.ReadAsync(lens, null, 1, $"https://dev.azure.com/fabrikam/_apis/wit/attachments/{Shot}", null));
        await Assert.ThrowsAsync<ArgumentException>(() => Attachments.ReadAsync(lens, null, 1, $"https://example.com/contoso/_apis/wit/attachments/{Shot}", null));
    }

    [Fact]
    public async Task Unreadable_comments_are_said_instead_of_no_images()
    {
        ((JsonObject)items.Items[1]["fields"]!)["System.Description"] = "text";
        commentsFail = true;
        Assert.Contains("the comments could not be read", (await Attachments.ReadAsync(lens, null, 1, null, null)).Text);
    }

    [Fact]
    public async Task A_markdown_comment_stays_markdown_when_edited_and_undone()
    {
        await WorkQueries.CommentAsync(lens, null, 1, "**New** for @[anna]", edit: "21");
        Assert.Contains("format=markdown", writes[0].Url);
        Assert.Equal("**New** for @<p-anna>", (string)JsonNode.Parse(writes[0].Body)!["text"]!);

        // A deleted markdown comment comes back as markdown, not as HTML.
        var preview = await WorkQueries.CommentAsync(lens, null, 1, null, delete: 21);
        var token = System.Text.RegularExpressions.Regex.Match(preview, "confirm=([0-9a-f]+)").Groups[1].Value;
        await WorkQueries.CommentAsync(lens, null, 1, null, delete: 21, confirm: token);
        var undo = System.Text.RegularExpressions.Regex.Match(await Audit.UndoAsync(lens, null, null), "confirm=([0-9a-f]+)").Groups[1].Value;
        await Audit.UndoAsync(lens, null, undo);
        Assert.Equal("POST", writes[^1].Method);
        Assert.Contains("format=markdown", writes[^1].Url);
        Assert.Equal(Text, (string)JsonNode.Parse(writes[^1].Body)!["text"]!);
    }

    [Fact]
    public async Task Adding_criteria_keeps_the_images_of_the_description()
    {
        // A Task has no criteria field: they become a section of its description, which is not rewritten.
        ((JsonObject)items.Items[2]["fields"]!)["System.Description"] = "<p>Form</p><img src=\"data:image/png;base64,AAAA\">";
        await WorkQueries.UpdateAsync(lens, null, "2", null, new WriteRequest { AcceptanceCriteria = "- saves" }, null, null, 3);
        var body = items.Patches.Single(p => p.Id == 2).Body;
        Assert.Contains("data:image/png;base64,AAAA", body);
        Assert.Contains("Acceptance criteria", body);
    }
}
