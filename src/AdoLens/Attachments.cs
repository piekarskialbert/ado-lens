using System.Text;
using System.Text.Json;

namespace AdoLens;

/// <summary>Files attached to work items: the list, their content for the model, saving them, adding one.</summary>
public static class Attachments
{
    const long MaxDownload = 20 * 1024 * 1024;
    const int MaxText = 12000;
    const string Rel = "AttachedFile";

    /// <summary>A file of the item; <paramref name="Data"/>: the picture itself, when it is embedded in the text.</summary>
    sealed record Attached(string Name, string Url, long? Size, string? Comment, byte[]? Data = null);

    static List<Attached> List(JsonElement wi) =>
        Json.Arr(wi, "relations").Where(r => Json.Str(r, "rel") == Rel).Select(r =>
        {
            var a = Json.Obj(r, "attributes");
            return new Attached(Json.Str(a, "name") ?? "(no name)", Json.Str(r, "url") ?? "",
                a.TryGetProperty("resourceSize", out var s) && s.TryGetInt64(out var n) ? n : null, Json.Str(a, "comment"));
        }).ToList();

    static readonly System.Text.RegularExpressions.Regex Img =
        new(@"<img\b[^>]*?\bsrc\s*=\s*(?<q>[""'])(?<src>.*?)\k<q>", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.Singleline);

    /// <summary>A markdown image: ![name](address), where the address may hold a pair of brackets and be followed by a size.</summary>
    internal static readonly System.Text.RegularExpressions.Regex MarkdownImage =
        new(@"!\[(?<alt>[^\]]*)\]\(\s*(?<src>(?:[^()\s]|\([^()\s]*\))+)[^)]*\)");

    static readonly System.Text.RegularExpressions.Regex AttachmentAddress =
        new(@"/_apis/wit/attachments/(?<id>[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})", System.Text.RegularExpressions.RegexOptions.IgnoreCase);

    /// <summary>The id of an attachment in its address, or null.</summary>
    internal static string? IdOf(string address) => AttachmentAddress.Match(address) is { Success: true } m ? m.Groups["id"].Value.ToLowerInvariant() : null;

    static string NameOf(string url) =>
        System.Text.RegularExpressions.Regex.Match(url, @"fileName=(?<n>[^&]+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase) is { Success: true } n
            ? Uri.UnescapeDataString(n.Groups["n"].Value) : "image.png";

    /// <summary>The addresses of the images in a text: HTML or markdown.</summary>
    internal static IEnumerable<string> ImageSources(string? text) =>
        string.IsNullOrEmpty(text) ? []
        : Img.Matches(text).Select(m => System.Net.WebUtility.HtmlDecode(m.Groups["src"].Value))
            .Concat(MarkdownImage.Matches(text).Select(m => m.Groups["src"].Value));

    /// <summary>The bytes of a "data:image/png;base64,…" address (a picture pasted from Word), or null.</summary>
    internal static byte[]? Embedded(string source)
    {
        var comma = source.IndexOf(',');
        if (!source.StartsWith("data:image/", StringComparison.OrdinalIgnoreCase) || comma < 0
            || !source[..comma].EndsWith(";base64", StringComparison.OrdinalIgnoreCase)) return null;
        try { return Convert.FromBase64String(source[(comma + 1)..]); }
        catch (FormatException) { return null; }
    }

    /// <summary>
    /// Images pasted into the text fields and the comments: stored as attachments that are not listed with them, or
    /// embedded in the text itself. The note says when the comments could not be read, so "no images" is never a guess.
    /// </summary>
    static async Task<(List<Attached> Images, string? Note)> InlineImagesAsync(Session session, JsonElement wi, CancellationToken ct)
    {
        var found = new List<Attached>();
        void From(string? text, string where, string shortName)
        {
            var embedded = 0;
            foreach (var source in ImageSources(text))
            {
                if (Embedded(source) is { } data)
                {
                    embedded++;
                    if (found.Any(f => f.Data is { } d && d.AsSpan().SequenceEqual(data))) continue;
                    var extension = ImageMime(data)?.Split('/')[1].Replace("jpeg", "jpg") ?? "png";
                    found.Add(new Attached($"{shortName}-{embedded}.{extension}", "", data.Length, $"pasted in {where}", data));
                }
                else if (IdOf(source) is { } id && !found.Any(f => IdOf(f.Url) == id))
                    found.Add(new Attached(NameOf(source), source, null, $"pasted in {where}"));
            }
        }
        var fields = Json.Obj(wi, "fields");
        if (fields.ValueKind == JsonValueKind.Object)
            // System.History repeats the latest comment, which is read below with its id.
            foreach (var f in fields.EnumerateObject().Where(f => f.Value.ValueKind == JsonValueKind.String && f.Name != "System.History"))
                From(f.Value.GetString(), f.Name.Split('.')[^1], f.Name.Split('.')[^1]);
        string? note = null;
        if (WorkItems.Field(wi, "System.TeamProject") is { } project)
            try
            {
                foreach (var c in await session.Work.CommentsAsync(project, WorkItems.Id(wi), 200, ct))
                {
                    var id = c.TryGetProperty("id", out var cid) ? cid.ToString() : "?";
                    From(Json.Str(c, "text"), $"comment {id} by {Json.Str(Json.Obj(c, "createdBy"), "displayName")} {Json.Str(c, "createdDate")?[..10]}", $"comment-{id}");
                }
            }
            catch (AdoApiException ex) { note = $"\nnote: the comments could not be read, images pasted there are missing ({Formatting.Collapse(ex.Message, 100)})"; }
        return (found, note);
    }

    /// <summary>
    /// The attachment id in <paramref name="file"/> when it is a GUID or the full address of an attachment. An address
    /// of another organization or host is refused: the PAT is for this one.
    /// </summary>
    internal static string? IdFrom(string file, string organization)
    {
        file = file.Trim();
        if (Guid.TryParseExact(file, "D", out var guid)) return guid.ToString("D");
        if (!Uri.TryCreate(file, UriKind.Absolute, out var uri) || uri.Scheme is not ("https" or "http")) return null;
        var own = uri.Host.Equals("dev.azure.com", StringComparison.OrdinalIgnoreCase)
                  && uri.AbsolutePath.StartsWith($"/{Uri.EscapeDataString(organization)}/", StringComparison.OrdinalIgnoreCase)
                  || uri.Host.Equals(organization + ".visualstudio.com", StringComparison.OrdinalIgnoreCase);
        if (!own || uri.Scheme != "https") throw new ArgumentException($"only attachments of the organization {organization} can be read, not {uri.Host}{uri.AbsolutePath}");
        return IdOf(uri.AbsolutePath) ?? throw new ArgumentException("the address is not one of a work item attachment (…/_apis/wit/attachments/<id>)");
    }

    /// <summary>At most this many files in one answer (file=all or a list of numbers).</summary>
    const int MaxMany = 8;

    static bool IsImage(Attached a) =>
        a.Comment?.StartsWith("pasted", StringComparison.Ordinal) == true
        || Path.GetExtension(a.Name).ToLowerInvariant() is ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".webp";

    static string Size(long? bytes) => bytes is not { } b ? "" : b < 1024 ? $" ({b} B)" : b < 1024 * 1024 ? $" ({b / 1024} KB)" : $" ({b / 1024.0 / 1024:0.#} MB)";

    /// <summary>
    /// Without <paramref name="file"/>: the attachments of the item and the images pasted into it. With it (name or
    /// number): its content for the model - text of a document (PDF, Word, Excel, PowerPoint, e-mail, ZIP list, text),
    /// or images (pictures, scanned PDF pages); with <paramref name="save"/> the file is streamed to disk instead and
    /// only its path comes back. Files too large or not readable get a link and the hint to save them.
    /// </summary>
    public static async Task<(string Text, List<(byte[] Bytes, string Mime)> Images)> ReadAsync(Lens lens, string? connection, int id, string? file,
        string? detail, string? pages = null, string? part = null, bool save = false, CancellationToken ct = default)
    {
        var session = lens.For(connection);
        var items = await session.Work.GetAsync([id], relations: true, ct: ct);
        if (items.Count == 0) return ($"no work item #{id} visible with this PAT", []);
        var (inline, note) = await InlineImagesAsync(session, items[0], ct);
        var attached = List(items[0]);
        // An image attached and shown in the text too is one file.
        var list = attached.Concat(inline.Where(i => i.Data is not null || !attached.Any(a => IdOf(a.Url) == IdOf(i.Url)))).ToList();
        var head = WorkItemFormat.Header(items[0]);
        static string Download(Attached a) => a.Url + (a.Url.Contains('?') ? "&" : "?") + "download=true";
        Task<byte[]> BytesAsync(Attached a) => a.Data is { } data ? Task.FromResult(data) : session.Client.GetBytesAsync(Download(a), MaxDownload, ct);
        // By id or address, as a comment names it: also when it is not (or no longer) in the list.
        Attached? byId = null;
        if (!string.IsNullOrWhiteSpace(file) && IdFrom(file, session.Config.Organization) is { } wantedId)
            byId = list.FirstOrDefault(a => IdOf(a.Url) == wantedId)
                   ?? new Attached(file.Contains("fileName=", StringComparison.OrdinalIgnoreCase) ? NameOf(file) : wantedId, $"_apis/wit/attachments/{wantedId}", null, null);
        if (list.Count == 0 && byId is null) return ($"{head}: no attachments and no pasted images{note}", []);
        if (string.IsNullOrWhiteSpace(file))
            return ($"{head}: {list.Count} file(s)\n" + string.Join('\n', list.Select((a, i) => $"{i + 1}. {a.Name}{Size(a.Size)}{(a.Comment is { Length: > 0 } c ? $" - {c}" : "")}")) +
                    $"{note}\nfile=<name, number or attachment id> reads one (documents as text, images and scans shown), file=all shows every image, file=\"1;3\" several; save=true saves it to disk (any size).", []);

        // Several at once: file=all (every image, pasted or attached) or numbers "1;3;4".
        var many = byId is not null ? null : file.Trim().ToLowerInvariant() is "all" or "images" ? list.Where(IsImage).ToList()
            : file.Split([';', ','], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries) is { Length: > 1 } numbers
                ? numbers.Select(x => int.TryParse(x, out var k) && k >= 1 && k <= list.Count ? list[k - 1] : null).OfType<Attached>().ToList()
                : null;
        if (many is not null)
        {
            if (many.Count == 0) return ($"{head}: no images among its {list.Count} file(s){note}", []);
            var shown = new StringBuilder($"{head}: {Math.Min(many.Count, MaxMany)} of {many.Count} file(s)");
            var images = new List<(byte[] Bytes, string Mime)>();
            foreach (var a in many.Take(MaxMany))
            {
                try
                {
                    var data = await BytesAsync(a);
                    var read = Documents.Read(a.Name, data, pages, part);
                    images.AddRange(read.Images);
                    shown.Append($"\n- {a.Name} ({Documents.Size(data.Length)}{(a.Comment is { Length: > 0 } c ? $", {c}" : "")})")
                         .Append(read.Images.Count > 0 ? $": {read.Images.Count} image(s)" : "")
                         .Append(read.Text is { Length: > 0 } t ? "\n" + Documents.Fit(t, MaxText / MaxMany, false) : "");
                }
                catch (AdoApiException ex) { shown.Append($"\n- {a.Name}: not read ({Formatting.Collapse(ex.Message, 80)})"); }
            }
            if (many.Count > MaxMany)
                shown.Append($"\n… {many.Count - MaxMany} more: file=\"{string.Join(';', many.Skip(MaxMany).Take(MaxMany).Select(a => list.IndexOf(a) + 1))}\" shows the next");
            return (shown.Append(note).ToString(), images);
        }

        var same = list.Select((a, i) => (a, i)).Where(x => x.a.Name.Equals(file.Trim(), StringComparison.OrdinalIgnoreCase)).ToList();
        if (same.Count > 1 && byId is null)
            return ($"{same.Count} files named {same[0].a.Name} on #{id}: pick one by number - {string.Join(", ", same.Select(x => $"file={x.i + 1}{Size(x.a.Size)}"))}", []);
        var pick = byId is not null ? byId : int.TryParse(file, out var n) && n >= 1 && n <= list.Count ? list[n - 1]
            : list.FirstOrDefault(a => a.Name.Equals(file.Trim(), StringComparison.OrdinalIgnoreCase))
              ?? list.FirstOrDefault(a => a.Name.Contains(file.Trim(), StringComparison.OrdinalIgnoreCase));
        if (pick is null) return ($"no file '{file}' on #{id}; files: {string.Join(", ", list.Select(a => a.Name))}", []);
        if (save)
        {
            var (folder, sub) = (Downloads.BaseDir(lens.Settings), id.ToString(System.Globalization.CultureInfo.InvariantCulture));
            return (pick.Data is { } embedded
                ? await Downloads.SaveAsync(async s => await s.WriteAsync(embedded, ct), folder, sub, pick.Name)
                : await Downloads.SaveAsync(session.Client, Download(pick), folder, sub, pick.Name, ct), []);
        }

        string Link(string why) => $"{pick.Name}{Size(pick.Size)}: {why}.\nsave=true saves it to disk (streamed, any size)" +
                                   (pick.Url.StartsWith("https", StringComparison.OrdinalIgnoreCase) ? $"; in a browser signed in to Azure DevOps: {pick.Url}" : "");
        if (pick.Size > MaxDownload) return (Link($"larger than {MaxDownload / 1024 / 1024} MB, too large to read here"), []);
        byte[] bytes;
        try { bytes = await BytesAsync(pick); }
        catch (AdoApiException ex) when (ex.Message.Contains("larger than", StringComparison.Ordinal)) { return (Link(ex.Message), []); }

        var content = Documents.Read(pick.Name, bytes, pages, part);
        if (content.Text is null && content.Images.Count == 0) return (Link(content.Note ?? "nothing readable as text"), []);
        var sb = new StringBuilder($"{pick.Name} ({Documents.Size(bytes.Length)}, {content.Kind}) from {head}");
        if (pick.Comment is { Length: > 0 } where) sb.Append($" ({where})");
        if (content.Note is not null) sb.Append($"\n{content.Note}");
        if (content.Images.Count > 0) sb.Append($"\n{content.Images.Count} image(s) attached");
        if (content.Text is not null) sb.Append("\n\n").Append(Documents.Fit(content.Text, MaxText, detail == "full"));
        return (sb.ToString(), content.Images);
    }

    /// <summary>An image recognized by its first bytes (pasted images may have no usable file name).</summary>
    internal static string? ImageMime(byte[] b) =>
        b.Length > 8 && b[0] == 0x89 && b[1] == 0x50 && b[2] == 0x4E && b[3] == 0x47 ? "image/png"
        : b.Length > 3 && b[0] == 0xFF && b[1] == 0xD8 && b[2] == 0xFF ? "image/jpeg"
        : b.Length > 6 && b[0] == 'G' && b[1] == 'I' && b[2] == 'F' ? "image/gif"
        : b.Length > 12 && b[0] == 'R' && b[1] == 'I' && b[2] == 'F' && b[3] == 'F' && b[8] == 'W' && b[9] == 'E' && b[10] == 'B' && b[11] == 'P' ? "image/webp"
        : null;

    /// <summary>The text of a file, or null when it has none (images, binaries).</summary>
    internal static string? Extract(string name, byte[] bytes) => Documents.Read(name, bytes).Text;

    /// <summary>Attaches a local file to a work item.</summary>
    public static async Task<string> AddAsync(Lens lens, string? connection, int id, string path, string? comment, CancellationToken ct = default)
    {
        if (!File.Exists(path)) throw new ArgumentException($"no file {path}");
        var info = new FileInfo(path);
        if (info.Length > 60L * 1024 * 1024) throw new ArgumentException("the file is larger than 60 MB");
        var session = lens.For(connection);
        var items = await session.Work.GetAsync([id], relations: false, ["System.Id", "System.TeamProject", "System.WorkItemType", "System.State", "System.Title"], ct);
        if (items.Count == 0) return $"no work item #{id} visible with this PAT";
        var project = WorkItems.Field(items[0], "System.TeamProject")!;
        var url = await session.Client.UploadAttachmentAsync(project, info.Name, await File.ReadAllBytesAsync(path, ct), ct);
        await session.Work.PatchAsync(id, [new { op = "add", path = "/relations/-", value = new { rel = Rel, url, attributes = new { comment = comment ?? "" } } }], ct);
        return $"attached {info.Name}{Size(info.Length)} to {WorkItemFormat.Header(items[0])}";
    }
}
