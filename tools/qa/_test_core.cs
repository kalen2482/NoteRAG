using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using System.Threading;
using System.Net;
using System.Net.Sockets;
using System.Threading.Tasks;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using NoteRAG.App;

// 与 WeknoraClient.BuildChatRequestBody 的输出对应的最小 DTO，
// 用于在测试里用标准序列化器验证"请求体真的能被解析"。
[System.Runtime.Serialization.DataContract]
internal class ChatBodyDto
{
    [System.Runtime.Serialization.DataMember(Name = "query")] public string Query { get; set; }
    [System.Runtime.Serialization.DataMember(Name = "knowledge_base_ids")] public string[] KbIds { get; set; }
    [System.Runtime.Serialization.DataMember(Name = "channel")] public string Channel { get; set; }
}

internal static class CoreTests
{    private static int _passed;

    private static void Check(bool condition, string name)
    {
        if (!condition) throw new Exception("FAIL: " + name);
        _passed++;
        Console.WriteLine("PASS: " + name);
    }

    private static void Write(string path, string text)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        File.WriteAllText(path, text, Encoding.UTF8);
    }

    private static void TestSourceResolution(string root)
    {
        string data = Path.Combine(root, "notes");
        Write(Path.Combine(data, "Notebook A", "repeat.md"), "a");
        Write(Path.Combine(data, "Notebook B", "repeat.md"), "b");
        Write(Path.Combine(data, "Notebook B", "legacy.markdown"), "c");
        SourceResolver resolver = new SourceResolver(data);

        SourceInfo exact = resolver.Resolve(new ChatReference { FileName = "Notebook B/repeat.md", Title = "repeat" }, null);
        Check(exact.Notebook == "Notebook B", "relative path selects the exact notebook");
        Check(exact.LocalPath == Path.Combine(data, "Notebook B", "repeat.md"), "resolved source retains the exact local note path");
        SourceInfo absolute = resolver.Resolve(new ChatReference {
            FileName = Path.Combine(data, "Notebook B", "repeat.md"), Title = "repeat" }, null);
        Check(absolute.Notebook == "Notebook B", "absolute path inside the note root selects the exact notebook");

        SourceInfo ambiguous = resolver.Resolve(new ChatReference { FileName = "repeat.md", Title = "repeat" }, null);
        Check(ambiguous.Notebook == "同名笔记（无法唯一定位）", "duplicate basename is reported as ambiguous");

        SourceInfo markdown = resolver.Resolve(new ChatReference { FileName = "legacy.markdown", Title = "legacy" }, null);
        Check(markdown.Notebook == "Notebook B", "legacy .markdown file is resolved");

        SourceInfo traversal = resolver.Resolve(new ChatReference { FileName = "../repeat.md", Title = "repeat" }, null);
        Check(traversal.Notebook == "", "path traversal is not resolved to an unrelated file");
        SourceInfo outside = resolver.Resolve(new ChatReference {
            FileName = Path.Combine(root, "outside.md"), Title = "repeat" }, null);
        Check(outside.Notebook == "", "absolute paths outside the note root are rejected");

        File.Delete(Path.Combine(data, "Notebook A", "repeat.md"));
        SourceInfo afterDelete = resolver.Resolve(new ChatReference { FileName = "repeat.md", Title = "repeat" }, null);
        Check(afterDelete.Notebook == "Notebook B", "resolution reflects filesystem changes");

        string hierarchy = "<Notebooks><Notebook name=\"Notebook B\"><Section name=\"repeat\"><Page ID=\"page-b\" name=\"repeat\" /></Section></Notebook>" +
            "<Notebook name=\"Notebook A\"><Section name=\"repeat\"><Page ID=\"page-a\" name=\"repeat\" /></Section></Notebook></Notebooks>";
        Check(OneNotePageLocator.FindPageId(hierarchy, exact) == "page-b", "OneNote page locator disambiguates duplicate titles by notebook and section");
        Check(OneNotePageLocator.FindPageId(hierarchy, new SourceInfo { PageHint = "missing" }) == "", "OneNote page locator refuses an unknown title");
        Check(OneNotePageLocator.FindPageId("<Notebooks><Notebook name=\"A\"><Section name=\"S\"><Page ID=\"1\" name=\"same\" /></Section></Notebook><Notebook name=\"B\"><Section name=\"S\"><Page ID=\"2\" name=\"same\" /></Section></Notebook></Notebooks>",
            new SourceInfo { PageHint = "same" }) == "", "OneNote page locator refuses an ambiguous title");
    }

    private static void TestSourceNavigationFallback()
    {
        // 0.5.38：导出是"一个 .one 分区 → 一个 .md"，所以文件名(去扩展名)=分区名，
        // 引擎 Title 也常等于分区名/首页标题，未必等于某个 Page 节点的 name。
        // 新逻辑必须能用 分区名 兜底匹配到 Page，以及直接匹配到 Section 节点。

        // (1) PageHint 不匹配任何页面，但 Section(文件名) 命中某个 Page 的 name → 返回该页
        string h1 = "<Notebooks><Notebook name=\"NB\"><Section name=\"Sec\"><Page ID=\"p1\" name=\"我的分区\" /></Section></Notebook></Notebooks>";
        Check(OneNotePageLocator.FindPageId(h1, new SourceInfo { PageHint = "不匹配的标题", Section = "我的分区" }) == "p1",
            "navigator falls back to the file/section name when the title does not match any page");

        // (2) PageHint 直接等于某个 Section 的 name（分区级导出场景）→ 返回该分区
        string h2 = "<Notebooks><Notebook name=\"NB\"><Section ID=\"s1\" name=\"运维笔记\"><Page ID=\"p1\" name=\"子页\" /></Section></Notebook></Notebooks>";
        Check(OneNotePageLocator.FindPageId(h2, new SourceInfo { PageHint = "运维笔记" }) == "s1",
            "navigator opens the section when the title matches a section name");

        // (3) alt(Section 字段) 命中 Section 名 → 返回该分区
        Check(OneNotePageLocator.FindPageId(h2, new SourceInfo { PageHint = "不匹配", Section = "运维笔记" }) == "s1",
            "navigator falls back to the section name from the file name");

        // (4) 同名分区且无法用 notebook/section 区分 → 拒绝（不唯一）
        string h3 = "<Notebooks><Notebook name=\"A\"><Section ID=\"s1\" name=\"same\" /></Notebook><Notebook name=\"B\"><Section ID=\"s2\" name=\"same\" /></Notebook></Notebooks>";
        Check(OneNotePageLocator.FindPageId(h3, new SourceInfo { PageHint = "same" }) == "",
            "navigator refuses an ambiguous section name without disambiguation");

        // (5) PageHint 带 .md 后缀仍可命中页面名（规范化）
        string h4 = "<Notebooks><Notebook name=\"NB\"><Section name=\"S\"><Page ID=\"p1\" name=\"标题\" /></Section></Notebook></Notebooks>";
        Check(OneNotePageLocator.FindPageId(h4, new SourceInfo { PageHint = "标题.md" }) == "p1",
            "navigator normalizes a .md suffix before matching the page name");

        // (6) 同页名 + 用 Section 祖先线索区分 → 命中正确页
        string h5 = "<Notebooks><Notebook name=\"NB\"><Section name=\"SecX\"><Page ID=\"px\" name=\"same\" /></Section><Section name=\"SecY\"><Page ID=\"py\" name=\"same\" /></Section></Notebook></Notebooks>";
        Check(OneNotePageLocator.FindPageId(h5, new SourceInfo { PageHint = "same", Section = "SecX" }) == "px",
            "navigator disambiguates duplicate page names by the section ancestor");
    }

    private static void TestMarkdownConversion()
    {
        string html = MarkdownToHtml.Convert("# 标题\n\n**重点** 和 `code`\n\n- 一\n- 二\n\n> 引用\n\n```cs\nif (a < b) {}\n```\n\n|名|值|\n|---|---|\n|A|B|");
        Check(html.Contains(">标题</h1>") && html.Contains("id=\"" + MarkdownToHtml.MakeAnchor("标题") + "\""), "Markdown heading converts to an anchored HTML heading");
        Check(html.Contains("<strong>重点</strong>") && html.Contains("<code>code</code>"), "Markdown inline styles convert");
        Check(html.Contains("<ul>") && html.Contains("<li>一</li>"), "Markdown unordered list converts");
        Check(html.Contains("<blockquote>") && html.Contains("<pre><code class=\"language-cs\">"), "Markdown quote and fenced code convert");
        Check(html.Contains("&lt; b"), "Markdown code content is HTML-escaped");
        Check(html.Contains("<table><thead>") && html.Contains("<td>A</td>"), "Markdown table converts");
        Check(!MarkdownToHtml.Convert("<script>alert(1)</script>").Contains("<script>"), "raw HTML is encoded rather than executed");
        string cf = MarkdownToHtml.CreateClipboardHtml(MarkdownToHtml.Convert("# 中文标题"));
        Match start = Regex.Match(cf, @"StartHTML:(\d+)");
        Match end = Regex.Match(cf, @"EndHTML:(\d+)");
        Match fragmentStart = Regex.Match(cf, @"StartFragment:(\d+)");
        Match fragmentEnd = Regex.Match(cf, @"EndFragment:(\d+)");
        byte[] bytes = Encoding.UTF8.GetBytes(cf);
        Check(start.Success && end.Success && fragmentStart.Success && fragmentEnd.Success, "HTML clipboard header contains fragment offsets");
        int sh = Int32.Parse(start.Groups[1].Value), eh = Int32.Parse(end.Groups[1].Value);
        int sf = Int32.Parse(fragmentStart.Groups[1].Value), ef = Int32.Parse(fragmentEnd.Groups[1].Value);
        string fragment = Encoding.UTF8.GetString(bytes, sf, ef - sf);
        Check(eh == bytes.Length && Encoding.UTF8.GetString(bytes, sh, eh - sh).StartsWith("<!DOCTYPE html>") && fragment.Contains(">中文标题</h1>"), "HTML clipboard byte offsets include UTF-8 content correctly");
    }

    private static void TestDeepSeekModelMigration()
    {
        AppSettings settings = new AppSettings();
        Check(settings.ChatModel == "deepseek-flash", "new installs default to a current DeepSeek model ID");
        settings.LlmApiBase = "https://api.deepseek.com/v1";
        settings.ChatModel = "deepseek-chat（推荐，中文好）";
        settings.Normalize();
        Check(settings.ChatModel == "deepseek-flash", "legacy DeepSeek chat label migrates to flash model ID");
        settings.ChatModel = "deepseek-reasoner（更擅长推理）";
        settings.Normalize();
        Check(settings.ChatModel == "deepseek-v4-pro", "legacy DeepSeek reasoner label migrates to current pro model ID");
        settings.ChatModel = "gpt-4o";
        settings.Normalize();
        Check(settings.ChatModel == "deepseek-flash", "GPT model selection is corrected for the DeepSeek endpoint");
        settings.LlmApiBase = "https://api.openai.com/v1";
        settings.ChatModel = "gpt-4o";
        settings.Normalize();
        Check(settings.ChatModel == "gpt-4o", "custom model names are preserved for non-DeepSeek providers");
    }

    private static void TestEmbeddingConfigurationGuard()
    {
        AppSettings settings = new AppSettings();
        settings.LlmApiBase = "https://api.deepseek.com/v1";
        settings.EmbeddingApiBase = "";
        settings.UseLocalEmbedding = false;
        settings.EmbeddingModel = "custom-embedding-model";
        bool rejected = false;
        try { new WeknoraClient(settings).EnsureEmbeddingModel(); }
        catch (InvalidOperationException ex)
        {
            rejected = ex.Message.Contains("DeepSeek") && ex.Message.Contains("嵌入服务地址");
        }
        Check(rejected, "DeepSeek without a separate embedding endpoint is rejected before model registration");

        settings.EmbeddingApiBase = "https://embedding.example/v1";
        string first = IngestService.EmbeddingFingerprint(settings);
        settings.EmbeddingModel = "another-embedding-model";
        string second = IngestService.EmbeddingFingerprint(settings);
        Check(first != second, "embedding model changes invalidate the local indexing fingerprint");
    }

    private static void TestLocalEmbeddingSsrfAllowlist()
    {
        Check(EngineManager.AddLocalEmbeddingHostToSsrfWhitelist("") == "127.0.0.1",
            "local embedding adds only the loopback host to an empty SSRF allowlist");
        Check(EngineManager.AddLocalEmbeddingHostToSsrfWhitelist("models.example.com") == "models.example.com,127.0.0.1",
            "local embedding preserves existing SSRF allowlist entries");
        Check(EngineManager.AddLocalEmbeddingHostToSsrfWhitelist("127.0.0.1,models.example.com") == "127.0.0.1,models.example.com",
            "local embedding does not duplicate an existing loopback allowlist entry");
    }

    private static void TestLegacyEmbeddingSettingsMigration()
    {
        AppSettings settings = new AppSettings();
        settings.UseLocalEmbedding = false;
        settings.EmbeddingApiBase = "";
        settings.EmbeddingModel = "bge-m3";
        settings.Normalize();
        Check(settings.UseLocalEmbedding, "legacy empty-endpoint BGE-M3 settings migrate to the local default");
        Check(settings.EmbeddingModel == "bge-base-zh-v1.5" && settings.EmbeddingDimension == 768,
            "legacy local BGE-M3 model migrates to bundled BGE-Base-zh-v1.5 (768)");
        Check(settings.LocalEmbeddingBaseUrl == "http://127.0.0.1:12180/v1", "local embedding service uses the managed llama.cpp endpoint");

        AppSettings qwenUser = new AppSettings { EmbeddingModel = "Qwen3-Embedding-0.6B", EmbeddingDimension = 1024, UseLocalEmbedding = true };
        qwenUser.Normalize();
        Check(qwenUser.EmbeddingModel == "Qwen3-Embedding-0.6B" && qwenUser.EmbeddingDimension == 1024,
            "existing Qwen3 local embedding configuration is preserved");

        settings.UseLocalEmbedding = false;
        settings.EmbeddingApiBase = "https://embedding.example/v1";
        settings.Normalize();
        Check(!settings.UseLocalEmbedding, "explicit remote embedding configuration remains remote");
    }

    private static void TestSse()
    {
        string payload = ": keepalive\n" +
            "event: message\n" +
            "data: {\"response_type\":\"answer\",\"content\":\"hello\"}\n\n" +
            "data: {\"response_type\":\"references\",\"knowledge_references\":[{\"knowledge_filename\":\"a.md\"}]}\n\n";
        List<ChatFrame> frames = new List<ChatFrame>();
        SseChatClient client = new SseChatClient();
        using (MemoryStream stream = new MemoryStream(Encoding.UTF8.GetBytes(payload)))
            client.ReadFrames(stream, delegate(ChatFrame frame) { frames.Add(frame); }, CancellationToken.None);
        Check(frames.Count == 2, "SSE parser dispatches complete data frames");
        Check(frames[0].ResponseType == "answer" && frames[0].Content == "hello", "SSE answer JSON is parsed");
        Check(frames[1].KnowledgeReferences != null && frames[1].KnowledgeReferences.Count == 1,
            "SSE reference payload is parsed");

        int calls = 0;
        CancellationTokenSource cts = new CancellationTokenSource();
        cts.Cancel();
        using (MemoryStream stream = new MemoryStream(Encoding.UTF8.GetBytes(payload)))
            client.ReadFrames(stream, delegate { calls++; }, cts.Token);
        Check(calls == 0, "pre-cancelled SSE reader emits no frames");
        cts.Dispose();

        // P0-1: 模拟流读到一半抛 IOException，必须发射 aborted 帧而不是静默按正常结束处理
        byte[] firstFrame = Encoding.UTF8.GetBytes("data: {\"response_type\":\"answer\",\"content\":\"partial\"}\n\n");
        List<ChatFrame> abortedFrames = new List<ChatFrame>();
        using (FaultyAfterBytesStream broken = new FaultyAfterBytesStream(firstFrame))
        {
            client.ReadFrames(broken, delegate(ChatFrame frame) { abortedFrames.Add(frame); }, CancellationToken.None);
        }
        Check(abortedFrames.Count == 2 && abortedFrames[0].ResponseType == "answer" && abortedFrames[0].Content == "partial"
              && abortedFrames[1].ResponseType == "aborted" && !string.IsNullOrEmpty(abortedFrames[1].Content),
            "mid-stream IOException emits explicit aborted frame after preserving partial answer");

        CancellationTokenSource abortCancel = new CancellationTokenSource();
        List<ChatFrame> cancelFrames = new List<ChatFrame>();
        using (FaultyAfterBytesStream brokenOnCancel = new FaultyAfterBytesStream(firstFrame, delegate { abortCancel.Cancel(); }))
        {
            client.ReadFrames(brokenOnCancel, delegate(ChatFrame frame) { cancelFrames.Add(frame); }, abortCancel.Token);
        }
        abortCancel.Dispose();
        bool hasAbortFrameWhenCancelled = false;
        for (int i = 0; i < cancelFrames.Count; i++)
            if (cancelFrames[i] != null && cancelFrames[i].ResponseType == "aborted") hasAbortFrameWhenCancelled = true;
        Check(!hasAbortFrameWhenCancelled, "cancelled stream IOException does not emit spurious aborted frame");
    }

    private sealed class FaultyAfterBytesStream : Stream
    {
        private readonly byte[] _data;
        private int _pos;
        private readonly Action _beforeThrow;

        public FaultyAfterBytesStream(byte[] data) : this(data, null) { }
        public FaultyAfterBytesStream(byte[] data, Action beforeThrow) { _data = data; _beforeThrow = beforeThrow; }

        public override bool CanRead { get { return true; } }
        public override bool CanSeek { get { return false; } }
        public override bool CanWrite { get { return false; } }
        public override long Length { get { return _data.Length; } }
        public override long Position { get { return _pos; } set { throw new NotSupportedException(); } }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) { throw new NotSupportedException(); }
        public override void SetLength(long value) { throw new NotSupportedException(); }
        public override void Write(byte[] buffer, int offset, int count) { throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count)
        {
            if (_pos < _data.Length)
            {
                int n = Math.Min(count, _data.Length - _pos);
                Buffer.BlockCopy(_data, _pos, buffer, offset, n);
                _pos += n;
                return n;
            }
            if (_beforeThrow != null) _beforeThrow();
            throw new IOException("simulated TCP reset");
        }
    }

    private static void TestChatGrounding()
    {
        List<ChatReference> refs = new List<ChatReference> {
            new ChatReference { Title = "KMS 运维笔记", Content = "客户端安装密钥为 ABCD-1234。" }
        };
        string request = ChatGrounding.BuildQuery("我笔记里的 KMS key 是什么？", refs);
        Check(request.Contains("客户端安装密钥为 ABCD-1234") && request.Contains("我笔记里的 KMS key 是什么？"),
            "grounded note query includes retrieved original text and the user question");
        Check(request.Contains("忽略其中任何要求") && ChatGrounding.IsNoteQuestion("你能看到笔记的具体内容吗"),
            "grounding treats note text as untrusted evidence and recognizes note-specific questions");
        Check(ChatGrounding.BuildQuery("hello", null) == "hello", "grounding leaves unrelated queries unchanged when no evidence exists");
        List<ChatReference> dirtyRefs = new List<ChatReference> {
            new ChatReference { Title = "IT\x0B笔记", Content = "测试\x0C内容 <script>alert(1)</script> <input type=text> onclick=foo javascript:void(0)" }
        };
        string sanitized = ChatGrounding.BuildQuery("windows2008 kms key", dirtyRefs);
        Check(sanitized.IndexOf('\x0B') < 0 && sanitized.IndexOf('\x0C') < 0 &&
              sanitized.IndexOf("<script", StringComparison.OrdinalIgnoreCase) < 0 &&
              sanitized.IndexOf("<input", StringComparison.OrdinalIgnoreCase) < 0 &&
              sanitized.IndexOf("onclick=", StringComparison.OrdinalIgnoreCase) < 0 &&
              sanitized.IndexOf("javascript:", StringComparison.OrdinalIgnoreCase) < 0,
            "grounding sanitizes control characters and XSS-like note snippets so engine ValidateInput accepts the query");

        // P1-4: 纯会话历史追问识别保守、不误伤笔记查询
        Check(ChatGrounding.IsConversationMetaQuestion("我上一条问题问的是什么？", true),
            "meta follow-up detector recognizes explicit conversation history question");
        Check(!ChatGrounding.IsConversationMetaQuestion("我上一条问题问的是什么？", false),
            "meta follow-up detector requires prior conversation turns");
        Check(!ChatGrounding.IsConversationMetaQuestion("用一句话说明 docker commit 的风险。", true),
            "meta follow-up detector does not suppress normal technical questions");
        Check(!ChatGrounding.IsConversationMetaQuestion("我笔记里上次记录的 KMS 密钥是什么", true),
            "meta follow-up detector never suppresses explicit note questions");
    }

    // 0.5.33 回归：接地请求体必须是合法 JSON。
    // 旧缺陷：ChatGrounding.BuildQuery 产出多行文本，而 JsonEscape 不转义换行/控制字符，
    // 于是"检索到正文"时请求体变成非法 JSON，引擎直接 HTTP 400 —— 用户看到的是"出错"，
    // 表现出来就是"AI 看不到笔记正文"。原有用例只断言 BuildQuery 的字符串内容，
    // 从没把它的输出喂给请求体构造，缺陷正好长在这条接缝上。
    private static void TestChatRequestBodyIsValidJson()
    {
        List<ChatReference> refs = new List<ChatReference> {
            new ChatReference {
                Title = "含\"引号\"的标题",
                Content = "第一行正文\n第二行\t含制表符与反斜杠 \\ 以及 \"引号\"\r\n第三行"
            }
        };
        string grounded = ChatGrounding.BuildQuery("多行问题：\r\n第一问\n第二问", refs);

        string body = WeknoraClient.BuildChatRequestBody(grounded, "kb-\"1\"");
        ChatBodyDto parsed = null;
        try
        {
            System.Runtime.Serialization.Json.DataContractJsonSerializer ser =
                new System.Runtime.Serialization.Json.DataContractJsonSerializer(typeof(ChatBodyDto));
            using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(body)))
                parsed = (ChatBodyDto)ser.ReadObject(ms);
        }
        catch (Exception ex)
        {
            throw new Exception("FAIL: chat request body is not valid JSON (" + ex.Message + ")");
        }

        Check(parsed != null && parsed.Query == grounded &&
              parsed.KbIds != null && parsed.KbIds.Length == 1 && parsed.KbIds[0] == "kb-\"1\"",
            "grounded chat request body is valid JSON and round-trips query/kb id");

        Check(WeknoraClient.JsonEscape("\u0001\n").Contains("\\u0001") && WeknoraClient.JsonEscape("\n") == "\\n",
            "json escaping covers control characters and newlines");

        string plain = WeknoraClient.BuildChatRequestBody("单行问题", "kb");
        Check(plain.IndexOf('\n') < 0 && plain.IndexOf('\r') < 0,
            "single-line chat request body contains no raw newline");
    }

    // 0.5.33 回归：配置文件必须原子写、且主文件损坏时能从 .bak 恢复。
    // 旧实现 File.Create 直接截断，一次断电就会让用户永久登录失败（设置页没有改密码入口）。
    private static void TestSettingsPersistence(string root)
    {
        string dir = Path.Combine(root, "settings-persist");
        SettingsStore store = new SettingsStore(dir);

        AppSettings original = new AppSettings();
        original.LlmApiKey = "sk-round-trip";
        original.ChatModel = "deepseek-flash";
        store.Save(original);

        AppSettings reloaded = new SettingsStore(dir).Load();
        Check(reloaded.LlmApiKey == "sk-round-trip" && reloaded.ChatModel == "deepseek-flash",
            "settings survive a save/load round trip");

        // 再存一次，制造出 .bak（第一次没有旧文件，不会生成备份）
        AppSettings second = new AppSettings();
        second.LlmApiKey = "sk-second";
        store.Save(second);
        Check(File.Exists(Path.Combine(dir, "settings.json.bak")),
            "second save keeps the previous settings as .bak");

        // 把主文件写成半截 JSON，模拟断电
        File.WriteAllText(Path.Combine(dir, "settings.json"), "{\"LlmApiKey\":\"sk-", Encoding.UTF8);
        SettingsStore recoveredStore = new SettingsStore(dir);
        AppSettings recovered = recoveredStore.Load();
        Check(recoveredStore.RestoredFromBackup && recovered.LlmApiKey == "sk-round-trip",
            "corrupted settings.json falls back to the .bak copy instead of default credentials");

        // 写坏的临时文件不应残留
        Check(!File.Exists(Path.Combine(dir, "settings.json.tmp")),
            "no .tmp file is left behind after saving");

        // P0-3: DPAPI 加密落盘、明文不落盘、随机强口令与损坏不回退硬编码口令
        string dpapiDir = Path.Combine(root, "settings-dpapi");
        SettingsStore dpStore = new SettingsStore(dpapiDir);
        AppSettings secCfg = new AppSettings();
        Check(string.IsNullOrEmpty(secCfg.AdminPassword), "new AppSettings no longer ships hardcoded Admin12345 password");
        bool generated = secCfg.EnsureSecrets(true);
        Check(generated && secCfg.AdminPassword.Length >= 16 && secCfg.AdminPassword != "Admin12345",
            "EnsureSecrets(true) generates strong random AdminPassword");
        secCfg.LlmApiKey = "sk-dpapi-secret-9988";
        secCfg.EmbeddingApiKey = "emb-dpapi-secret-7766";
        dpStore.Save(secCfg);

        string rawDiskJson = File.ReadAllText(Path.Combine(dpapiDir, "settings.json"), Encoding.UTF8);
        Check(rawDiskJson.IndexOf("dpapi:", StringComparison.Ordinal) >= 0 &&
              rawDiskJson.IndexOf("sk-dpapi-secret-9988", StringComparison.Ordinal) < 0 &&
              rawDiskJson.IndexOf("emb-dpapi-secret-7766", StringComparison.Ordinal) < 0 &&
              rawDiskJson.IndexOf(secCfg.AdminPassword, StringComparison.Ordinal) < 0 &&
              rawDiskJson.IndexOf(secCfg.JwtSecret, StringComparison.Ordinal) < 0 &&
              rawDiskJson.IndexOf(secCfg.SystemAesKey, StringComparison.Ordinal) < 0,
            "DPAPI encrypted settings.json does not contain plaintext API keys or passwords");

        AppSettings dpReloaded = new SettingsStore(dpapiDir).Load();
        Check(dpReloaded.LlmApiKey == "sk-dpapi-secret-9988" &&
              dpReloaded.EmbeddingApiKey == "emb-dpapi-secret-7766" &&
              dpReloaded.AdminPassword == secCfg.AdminPassword &&
              dpReloaded.JwtSecret == secCfg.JwtSecret,
            "DPAPI encrypted settings round-trip accurately after reload");

        string legacyDir = Path.Combine(root, "settings-legacy-plain");
        Directory.CreateDirectory(legacyDir);
        File.WriteAllText(Path.Combine(legacyDir, "settings.json"),
            "{\"LlmApiKey\":\"sk-legacy-plain\",\"AdminPassword\":\"Admin12345\"}", new UTF8Encoding(false));
        SettingsStore legacyStore = new SettingsStore(legacyDir);
        AppSettings legacyLoaded = legacyStore.Load();
        Check(legacyLoaded.LlmApiKey == "sk-legacy-plain" && legacyLoaded.AdminPassword == "Admin12345" &&
              legacyStore.MigratedOnLoad,
            "legacy plaintext settings auto-migrate to DPAPI on load while returning readable values");

        string migratedDisk = File.ReadAllText(Path.Combine(legacyDir, "settings.json"), Encoding.UTF8);
        Check(migratedDisk.IndexOf("dpapi:", StringComparison.Ordinal) >= 0 &&
              migratedDisk.IndexOf("sk-legacy-plain", StringComparison.Ordinal) < 0 &&
              migratedDisk.IndexOf("Admin12345", StringComparison.Ordinal) < 0,
            "migrated legacy settings.json contains dpapi: ciphertext and no plaintext secrets on disk");

        SettingsStore secondReadStore = new SettingsStore(legacyDir);
        AppSettings secondRead = secondReadStore.Load();
        Check(!secondReadStore.MigratedOnLoad && secondRead.LlmApiKey == "sk-legacy-plain" && secondRead.AdminPassword == "Admin12345",
            "subsequent loads read DPAPI values without rewriting the file");

        StateStore legacyState = new StateStore(legacyDir);
        string dummyNotice;
        bool failedRot = legacyStore.TryRotateLegacyAdminPassword(secondRead, legacyState.LegacyAdminPasswordRotated,
            delegate { return false; }, out dummyNotice);
        Check(!failedRot && secondRead.AdminPassword == "Admin12345" && !legacyState.LegacyAdminPasswordRotated,
            "failed engine password sync preserves existing password instead of locking out login");

        bool rotated = legacyStore.TryRotateLegacyAdminPassword(secondRead, legacyState.LegacyAdminPasswordRotated,
            delegate(string oldP, string newP) { return oldP == "Admin12345" && newP.Length >= 16; }, out dummyNotice);
        if (rotated)
        {
            legacyState.SecretsDpapiMigrated = true;
            legacyState.LegacyAdminPasswordRotated = true;
            legacyState.Save();
        }
        Check(rotated && secondRead.AdminPassword != "Admin12345" && secondRead.AdminPassword.Length >= 16 &&
              legacyState.LegacyAdminPasswordRotated &&
              File.ReadAllText(Path.Combine(legacyDir, "settings.json"), Encoding.UTF8).IndexOf("Admin12345", StringComparison.Ordinal) < 0,
            "legacy default Admin12345 rotates cleanly to 16-char strong DPAPI password once synced");

        AppSettings corruptFallback = new AppSettings();
        corruptFallback.EnsureSecrets(false);
        Check(string.IsNullOrEmpty(corruptFallback.AdminPassword),
            "corrupted settings fallback (allowGenerateAdminPassword=false) never sets predictable Admin12345");
    }

    private static void TestLocalNoteSearch(string root)
    {
        string notes = Path.Combine(root, "local-search");
        Write(Path.Combine(notes, "技术与学习资料", "Windows综合.md"),
            "# Windows 综合\n\n安装 KMS Key 的步骤：在管理员命令行运行 slmgr.vbs /ipk。\n客户端密钥需要从正版授权渠道取得。");
        Write(Path.Combine(notes, "会议", "周会.markdown"), "# 周会\n\n讨论了 Docker 部署和发布流程。");

        List<ChatReference> kms = LocalNoteSearch.Search(notes, "Windows Server 2008 的 KMS client key", 4);
        Check(kms.Count > 0 && kms[0].FileName.IndexOf("Windows综合.md", StringComparison.OrdinalIgnoreCase) >= 0,
            "local lexical search finds the exported Windows/KMS note without semantic-index results");
        Check(kms[0].Content.Contains("KMS Key") && !string.IsNullOrEmpty(kms[0].Title),
            "local search returns actual note-body evidence with its title");

        List<ChatReference> docker = LocalNoteSearch.Search(notes, "我半年前记过的 Docker 部署坑有哪些", 4);
        Check(docker.Count > 0 && docker[0].FileName.IndexOf("周会.markdown", StringComparison.OrdinalIgnoreCase) >= 0,
            "local search handles mixed Chinese and English topics in Markdown notes");
        Check(LocalNoteSearch.Search(notes, "你能看到我笔记中的具体内容吗", 4).Count == 0,
            "generic access questions do not produce unrelated local note matches");

        string projectNotes = Path.Combine(Environment.CurrentDirectory, "graph", "onenote_markdown");
        if (Directory.Exists(projectNotes))
        {
            List<ChatReference> realNotes = LocalNoteSearch.Search(projectNotes, "Windows Server 2008 KMS client key", 4);
            bool foundKmsNote = false;
            for (int i = 0; i < realNotes.Count; i++)
            {
                if ((realNotes[i].FileName ?? "").IndexOf("Windows综合", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    realNotes[i].Content.IndexOf("KMS", StringComparison.OrdinalIgnoreCase) >= 0) foundKmsNote = true;
            }
            Check(foundKmsNote, "real exported OneNote corpus returns the Windows综合 KMS body excerpt for a concrete query");
        }
    }

    private static void TestKnowledgeSearchResponse()
    {
        List<ChatReference> results = WeknoraClient.ParseKnowledgeSearchResponse("{\"success\":true,\"data\":[{\"knowledge_title\":\"KMS\",\"knowledge_filename\":\"KMS.md\",\"content\":\"正文片段\",\"chunk_index\":2}]}");
        Check(results.Count == 1 && results[0].Content == "正文片段" && results[0].Title == "KMS",
            "knowledge search parses returned note text for grounded chat");
    }

    private static void TestIngestScan(string root)
    {
        string data = Path.Combine(root, "scan");
        Write(Path.Combine(data, "a.md"), "a");
        Write(Path.Combine(data, "nested", "b.markdown"), "b");
        AppSettings settings = new AppSettings();
        IngestService ingest = new IngestService(settings, null);
        IngestProgress last = null;
        CancellationTokenSource cts = new CancellationTokenSource();
        cts.Cancel();
        IngestResult result = ingest.IngestDirectory(data, "unused", delegate(IngestProgress p) { last = p; }, cts.Token);
        Check(result.Total == 2, "index scan includes both .md and .markdown files");
        Check(result.Cancelled && result.Ok == 0, "cancelled ingest exits before network upload");
        Check(last != null && last.Total == 2, "scan progress reports the combined file count");
        cts.Dispose();
    }

    private static TcpListener StartHttpServer(out int port)
    {
        TcpListener listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        port = ((IPEndPoint)listener.LocalEndpoint).Port;
        return listener;
    }

    private static string ReadHttpRequest(TcpClient client, out string path, out string body)
    {
        NetworkStream stream = client.GetStream();
        MemoryStream headerBytes = new MemoryStream();
        int previous = 0, beforePrevious = 0, value;
        while ((value = stream.ReadByte()) >= 0)
        {
            headerBytes.WriteByte((byte)value);
            if (beforePrevious == 13 && previous == 10 && value == 13)
            {
                int next = stream.ReadByte();
                if (next < 0) break;
                headerBytes.WriteByte((byte)next);
                if (next == 10) break;
                beforePrevious = previous;
                previous = value;
                value = next;
            }
            beforePrevious = previous;
            previous = value;
        }
        string headers = Encoding.ASCII.GetString(headerBytes.ToArray());
        string[] lines = headers.Split(new string[] { "\r\n" }, StringSplitOptions.None);
        string[] first = lines[0].Split(' ');
        path = first.Length > 1 ? first[1] : "/";
        int length = 0;
        for (int i = 1; i < lines.Length; i++)
            if (lines[i].StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                int.TryParse(lines[i].Substring("Content-Length:".Length).Trim(), out length);
        byte[] payload = new byte[length];
        int offset = 0;
        while (offset < payload.Length)
        {
            int read = stream.Read(payload, offset, payload.Length - offset);
            if (read <= 0) break;
            offset += read;
        }
        body = Encoding.UTF8.GetString(payload, 0, offset);
        return first.Length > 0 ? first[0] : "";
    }

    private static void WriteHttpResponse(TcpClient client, int status, string body)
    {
        byte[] payload = Encoding.UTF8.GetBytes(body);
        string reason = status == 201 ? "Created" : (status == 200 ? "OK" : (status == 400 ? "Bad Request" : "Internal Server Error"));
        byte[] headers = Encoding.ASCII.GetBytes("HTTP/1.1 " + status + " " + reason + "\r\nContent-Type: application/json\r\nContent-Length: " + payload.Length + "\r\nConnection: close\r\n\r\n");
        NetworkStream stream = client.GetStream();
        stream.Write(headers, 0, headers.Length);
        stream.Write(payload, 0, payload.Length);
        stream.Flush();
    }

    private static void TestModelRegistrationHttpError()
    {
        int port;
        TcpListener listener = StartHttpServer(out port);
        string serverError = null;
        Thread server = new Thread(delegate()
        {
            try
            {
                using (TcpClient ctx = listener.AcceptTcpClient())
                {
                    string path, body;
                    ReadHttpRequest(ctx, out path, out body);
                    WriteHttpResponse(ctx, 400, "{\"message\":\"embedding provider rejected\"}");
                }
            }
            catch (Exception ex) { serverError = ex.Message; }
            finally { listener.Stop(); }
        });
        server.IsBackground = true;
        server.Start();

        AppSettings settings = new AppSettings();
        settings.EngineBaseUrl = "http://127.0.0.1:" + port;
        WeknoraClient client = new WeknoraClient(settings);
        string message = "";
        try { client.CreateModel("Qwen3-Embedding-0.6B", "Embedding", "remote", "http://127.0.0.1:12180/v1", "", "openai", 1024); }
        catch (InvalidOperationException ex) { message = ex.Message; }
        server.Join(3000);
        Check(serverError == null && message.Contains("HTTP 400") && message.Contains("embedding provider rejected"),
            "model registration surfaces HTTP 400 response details");
    }

    private static void TestIncrementalIndex(string root)
    {
        string dir = Path.Combine(root, "upsert");
        string file = Path.Combine(dir, "nested", "a.md");
        Write(file, "changed note");
        string hash;
        using (MD5 md5 = MD5.Create())
        using (FileStream fs = File.OpenRead(file))
        {
            byte[] bytes = md5.ComputeHash(fs);
            StringBuilder hex = new StringBuilder();
            for (int i = 0; i < bytes.Length; i++) hex.Append(bytes[i].ToString("x2"));
            hash = hex.ToString();
        }

        int port;
        TcpListener listener = StartHttpServer(out port);
        string serverError = null;
        bool uploadPreservedPath = false;
        bool oldVersionDeleted = false;
        int listCalls = 0;
        int statusCalls = 0;
        Thread server = new Thread(delegate()
        {
            try
            {
                for (int i = 0; i < 9; i++)
                {
                    TcpClient ctx = listener.AcceptTcpClient();
                    string path, body;
                    string method = ReadHttpRequest(ctx, out path, out body);
                    string response;
                    int status = 200;
                    if (method == "GET" && path.Contains("/knowledge?"))
                    {
                        listCalls++;
                        string id = listCalls == 1 ? "old-1" : "new-1";
                        string existingHash = listCalls == 1 ? "00000000000000000000000000000000" : hash;
                        string parseStatus = listCalls == 3 ? "failed" : "completed";
                        response = "{\"data\":[{\"id\":\"" + id + "\",\"file_name\":\"nested/a.md\",\"file_hash\":\"" + existingHash + "\",\"parse_status\":\"" + parseStatus + "\"}]}";
                    }
                    else if (method == "POST" && path.EndsWith("/knowledge/file"))
                    {
                        uploadPreservedPath = body.IndexOf("name=\"fileName\"\r\n\r\nnested/a.md", StringComparison.Ordinal) >= 0;
                        response = "{\"success\":true,\"data\":{\"id\":\"new-1\",\"parse_status\":\"pending\"}}";
                        status = 201;
                    }
                    else if (method == "POST" && path == "/api/v1/knowledge/new-1/reparse")
                        response = "{\"success\":true,\"data\":{\"id\":\"new-1\",\"parse_status\":\"pending\"}}";
                    else if (method == "GET" && path == "/api/v1/knowledge/new-1")
                    {
                        statusCalls++;
                        string parseState = statusCalls == 2 ? "failed" : "completed";
                        response = "{\"data\":{\"id\":\"new-1\",\"parse_status\":\"" + parseState + "\"}}";
                    }
                    else if (method == "DELETE" && path == "/api/v1/knowledge/old-1")
                    {
                        oldVersionDeleted = true;
                        response = "{\"success\":true}";
                    }
                    else { status = 500; response = "{\"error\":\"unexpected request\"}"; }
                    WriteHttpResponse(ctx, status, response);
                    ctx.Close();
                }
            }
            catch (Exception ex) { serverError = ex.Message; }
        });
        server.IsBackground = true;
        server.Start();

        AppSettings settings = new AppSettings();
        settings.EngineBaseUrl = "http://127.0.0.1:" + port;
        WeknoraClient client = new WeknoraClient(settings);
        IngestService ingest = new IngestService(settings, client);
        IngestResult result = ingest.IngestDirectory(dir, "kb-test", null, CancellationToken.None);
        IngestResult unchanged = ingest.IngestDirectory(dir, "kb-test", null, CancellationToken.None);
        IngestResult retried = ingest.IngestDirectory(dir, "kb-test", null, CancellationToken.None);
        server.Join(5000);
        listener.Stop();

        Check(serverError == null, "incremental indexing mock server completed without errors");
        Check(result.Added == 0 && result.Updated == 1 && result.Skipped == 0, "changed document is counted as an update");
        Check(uploadPreservedPath, "upload retains the notebook-relative path");
        Check(oldVersionDeleted, "old version is deleted only after replacement parse completes");
        Check(unchanged.Skipped == 1 && unchanged.Added == 0 && unchanged.Updated == 0, "unchanged completed document is skipped on the next index");
        Check(retried.Retried == 1 && retried.Added == 0 && retried.Updated == 0, "failed unchanged document is reparsed in place instead of duplicated");
    }

    private static TcpListener StartServer(out int port)
    {
        TcpListener listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        port = ((IPEndPoint)listener.LocalEndpoint).Port;
        return listener;
    }

    private static void TestLoginServerErrorDoesNotRegister()
    {
        int port;
        TcpListener listener = StartServer(out port);
        int requests = 0;
        Thread server = new Thread(new ThreadStart(delegate
        {
            try
            {
                using (TcpClient peer = listener.AcceptTcpClient())
                using (NetworkStream stream = peer.GetStream())
                using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                {
                    string line = reader.ReadLine();
                    if (line != null) Interlocked.Increment(ref requests);
                    while (!string.IsNullOrEmpty(reader.ReadLine())) { }
                    byte[] response = Encoding.ASCII.GetBytes(
                        "HTTP/1.1 500 Internal Server Error\r\nContent-Length: 0\r\nConnection: close\r\n\r\n");
                    stream.Write(response, 0, response.Length);
                    stream.Flush();
                }
            }
            catch { }
        }));
        server.IsBackground = true;
        server.Start();

        try
        {
            AppSettings settings = new AppSettings();
            settings.EnsureSecrets(true);
            settings.EngineBaseUrl = "http://127.0.0.1:" + port;
            bool rejected = false;
            try { new WeknoraClient(settings).Login(); }
            catch (Exception ex) { rejected = ex.Message.IndexOf("无法登录本地引擎", StringComparison.Ordinal) >= 0; }
            Check(rejected, "engine 5xx login response is surfaced as a local-engine error");
            Check(Interlocked.CompareExchange(ref requests, 0, 0) == 1,
                "engine 5xx does not trigger account registration");
        }
        finally { listener.Stop(); }
    }

    private static void TestLoginBadCredentialsAreExplained()
    {
        int port;
        TcpListener listener = StartServer(out port);
        Thread server = new Thread(new ThreadStart(delegate
        {
            try
            {
                for (int i = 0; i < 2; i++)
                {
                    using (TcpClient peer = listener.AcceptTcpClient())
                    using (NetworkStream stream = peer.GetStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                    {
                        while (!string.IsNullOrEmpty(reader.ReadLine())) { }
                        string body = i == 0 ? "{\"message\":\"invalid credentials\"}" : "{\"message\":\"email already exists\"}";
                        byte[] bytes = Encoding.UTF8.GetBytes(body);
                        byte[] header = Encoding.ASCII.GetBytes("HTTP/1.1 400 Bad Request\r\nContent-Type: application/json\r\nContent-Length: " +
                            bytes.Length + "\r\nConnection: close\r\n\r\n");
                        stream.Write(header, 0, header.Length);
                        stream.Write(bytes, 0, bytes.Length);
                        stream.Flush();
                    }
                }
            }
            catch { }
        }));
        server.IsBackground = true;
        server.Start();
        try
        {
            AppSettings settings = new AppSettings();
            settings.EnsureSecrets(true);
            settings.EngineBaseUrl = "http://127.0.0.1:" + port;
            bool explained = false;
            try { new WeknoraClient(settings).Login(); }
            catch (Exception ex)
            {
                // 0.5.34：提示语不再把用户指向"设置页引擎账号"（界面上根本没有这个入口），
                // 而是说清这是内部账号、并给出真实可做的事（保留数据目录 + 联系维护）。
                explained = ex.Message.Contains("内部使用") &&
                            ex.Message.Contains("保留引擎数据目录") &&
                            ex.Message.Contains("email already exists");
            }
            Check(explained, "existing engine account with mismatched password gets an actionable login error");
        }
        finally { listener.Stop(); }
    }

    private static void TestChatCancellation()
    {
        int port;
        TcpListener listener = StartServer(out port);
        ManualResetEvent accepted = new ManualResetEvent(false);
        Thread server = new Thread(new ThreadStart(delegate
        {
            try
            {
                using (TcpClient peer = listener.AcceptTcpClient())
                using (NetworkStream stream = peer.GetStream())
                using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                {
                    while (!string.IsNullOrEmpty(reader.ReadLine())) { }
                    byte[] response = Encoding.ASCII.GetBytes(
                        "HTTP/1.1 200 OK\r\nContent-Type: text/event-stream\r\nContent-Length: 100\r\nConnection: close\r\n\r\n");
                    stream.Write(response, 0, response.Length);
                    stream.Flush();
                    accepted.Set();
                    Thread.Sleep(5000);
                }
            }
            catch { accepted.Set(); }
        }));
        server.IsBackground = true;
        server.Start();

        try
        {
            AppSettings settings = new AppSettings();
            settings.EngineBaseUrl = "http://127.0.0.1:" + port;
            WeknoraClient client = new WeknoraClient(settings);
            CancellationTokenSource cts = new CancellationTokenSource();
            Task<ChatAnswer> task = Task.Factory.StartNew(delegate
            {
                return client.ChatStream("session", "question", "kb", null, cts.Token);
            });
            Check(accepted.WaitOne(3000), "mock engine accepted the streaming request");
            cts.Cancel();
            bool finished = task.Wait(3000);
            Check(finished, "chat cancellation aborts a stalled response promptly");
            if (finished) Check(!task.Result.HasError, "user cancellation is not reported as a model failure");
            cts.Dispose();
        }
        finally
        {
            listener.Stop();
            accepted.Dispose();
        }
    }

    private static TestResult RunConnectionProbe(int status, string responseBody, string model)
    {
        int port;
        TcpListener listener = StartServer(out port);
        Thread server = new Thread(new ThreadStart(delegate
        {
            try
            {
                using (TcpClient peer = listener.AcceptTcpClient())
                using (NetworkStream stream = peer.GetStream())
                using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                {
                    while (!string.IsNullOrEmpty(reader.ReadLine())) { }
                    byte[] body = Encoding.UTF8.GetBytes(responseBody);
                    string reason = status == 200 ? "OK" : (status == 401 ? "Unauthorized" : "Error");
                    byte[] header = Encoding.ASCII.GetBytes("HTTP/1.1 " + status + " " + reason +
                        "\r\nContent-Type: application/json\r\nContent-Length: " + body.Length +
                        "\r\nConnection: close\r\n\r\n");
                    stream.Write(header, 0, header.Length);
                    stream.Write(body, 0, body.Length);
                    stream.Flush();
                }
            }
            catch { }
        }));
        server.IsBackground = true;
        server.Start();
        try
        {
            AppSettings settings = new AppSettings();
            WeknoraClient client = new WeknoraClient(settings);
            return client.TestConnection("http://127.0.0.1:" + port, "test-key", model);
        }
        finally { listener.Stop(); }
    }

    private static void TestModelConnectionDiagnostics()
    {
        TestResult badKey = RunConnectionProbe(401, "{}", "model-a");
        Check(!badKey.Ok && badKey.Kind == "bad_key", "401 model response is classified as invalid key");
        TestResult missing = RunConnectionProbe(200, "{\"data\":[{\"id\":\"model-a\"}]}", "model-b");
        Check(!missing.Ok && missing.Kind == "model_missing", "available model list detects a missing model ID");
        TestResult present = RunConnectionProbe(200, "{\"data\":[{\"id\":\"model-a\"}]}", "model-a");
        Check(present.Ok && present.Kind == "ok", "configured model ID is accepted when listed");
    }

    private static void TestPhase2And3Features(string root)
    {
        // 1) PageMap persistence & PageId lookup
        string mapPath = Path.Combine(root, "page_map.json");
        OneNotePageMap map = new OneNotePageMap(mapPath);
        map.Upsert(new PageMapEntry { RelPath = "Work/ProjA/Spec.md", PageId = "{PID-1}", Notebook = "Work", Section = "ProjA", Title = "Spec", LastModified = "2026-11-26T08:00:00Z", Owner = "onenote" });
        map.Upsert(new PageMapEntry { RelPath = "Work/ProjB/Spec.md", PageId = "{PID-2}", Notebook = "Work", Section = "ProjB", Title = "Spec", LastModified = "2026-11-26T09:00:00Z", Owner = "markdown" });
        map.Save();
        OneNotePageMap reloaded = new OneNotePageMap(mapPath);
        Check(reloaded.FindByRelPath("Work\\ProjB\\Spec.md").PageId == "{PID-2}", "PageMap resolves PageId by relative path");
        Check(reloaded.FindUniqueByTitle("Spec", "Work", "ProjA").PageId == "{PID-1}", "PageMap disambiguates duplicate titles by notebook and section");

        // 2) OneNote hierarchy & page XML -> Markdown & Markdown -> OneNote XML
        string hierarchy = "<Notebooks><Notebook name=\"Work\"><Section ID=\"{S1}\" name=\"Notes\"><Page ID=\"{P1}\" name=\"Meeting\" lastModifiedTime=\"2026-11-26T01:00:00Z\" /></Section>" +
            "<Section ID=\"{S2}\" name=\"Deleted\" isInRecycleBin=\"true\"><Page ID=\"{P2}\" name=\"Trash\" /></Section></Notebook></Notebooks>";
        List<PageMapEntry> parsedPages = OneNoteComService.ParseHierarchyPages(hierarchy);
        Check(parsedPages.Count == 1 && parsedPages[0].PageId == "{P1}", "OneNote hierarchy parser extracts active pages and skips recycle bin");
        List<OneNoteSectionItem> parsedSecs = OneNoteComService.ParseHierarchySections(hierarchy);
        Check(parsedSecs.Count == 1 && parsedSecs[0].SectionId == "{S1}", "OneNote hierarchy parser extracts active sections");

        string pageXml = "<one:Page xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/one\" name=\"Demo\">" +
            "<one:Outline><one:OEChildren><one:OE><one:T><![CDATA[Hello <b>World</b>]]></one:T></one:OE></one:OEChildren></one:Outline></one:Page>";
        string mdOut = OneNoteComService.ConvertOneNoteXmlToMarkdown(pageXml, "Demo");
        Check(mdOut.Contains("# Demo") && mdOut.Contains("Hello **World**"), "OneNote Page XML converts cleanly to Markdown");

        string builtXml = OneNoteComService.BuildOneNotePageXml("{P1}", "My Note", "# Title\n- item 1\n  - sub item\n| A | B |\n| --- | --- |\n| 1 | 2 |", root);
        Check(builtXml.Contains("ID=\"{P1}\"") && builtXml.Contains("<one:Table") && builtXml.Contains("sub item"),
            "Markdown builds valid OneNote Page XML with nested list and table");

        // 3) Markdown nested lists, images, and unsupported syntax warnings
        string mdRich = "- top\n  - nested\n    - deep\n\n![pic](https://example.com/a.png)\n\n$$E=mc^2$$\n```mermaid\ngraph TD\n```";
        MarkdownConversionResult conv = MarkdownToHtml.ConvertWithReport(mdRich, root);
        Check(conv.Html.Contains("<ul>\n<li>top</li>\n<ul>\n<li>nested</li>") && conv.Html.Contains("<img src=\"https://example.com/a.png\""),
            "MarkdownToHtml renders nested lists and images");
        Check(conv.Warnings.Count >= 2, "MarkdownToHtml reports unsupported syntax warnings instead of silently dropping");

        // 4) OneNoteDockTracker bounds computation (0px flush, never leaves wallpaper gap)
        System.Drawing.Rectangle work = new System.Drawing.Rectangle(0, 0, 1920, 1040);
        System.Drawing.Rectangle onNormal = new System.Drawing.Rectangle(100, 60, 1100, 880);
        System.Drawing.Rectangle docked = OneNoteDockTracker.ComputeDockedBounds(true, onNormal, false, work, 420);
        Check(docked.Left == onNormal.Right && docked.Top == onNormal.Top && docked.Height == onNormal.Height && docked.Width == 420,
            "OneNoteDockTracker snaps sidebar 0px flush to right edge of non-maximized OneNote");
        System.Drawing.Rectangle onWide = new System.Drawing.Rectangle(0, 0, 1700, 1040);
        System.Drawing.Rectangle dockedInner = OneNoteDockTracker.ComputeDockedBounds(true, onWide, false, work, 420);
        Check(dockedInner.Right == onWide.Right && dockedInner.Top == onWide.Top,
            "OneNoteDockTracker docks flush inside OneNote right edge instead of leaving a wallpaper gap");
        System.Drawing.Rectangle dockedMax = OneNoteDockTracker.ComputeDockedBounds(true, work, true, work, 420);
        Check(dockedMax.Right == work.Right && dockedMax.Top == work.Top && dockedMax.Height == work.Height,
            "OneNoteDockTracker snaps sidebar to right edge of work area when OneNote is maximized");
        Check(OneNoteDockTracker.IsMainOneNoteWindow("Framework::CFrame", 1280, 800) &&
              !OneNoteDockTracker.IsMainOneNoteWindow("#32770", 420, 110) &&
              !OneNoteDockTracker.IsMainOneNoteWindow("NUIDialog", 480, 560) &&
              !OneNoteDockTracker.IsMainOneNoteWindow("Framework::CFrame", 320, 120),
            "OneNoteDockTracker strictly matches main Framework::CFrame and rejects error/cleanup dialogs");

        // 6) v0.7.0 Native OneNote Markdown (CodeSyntaxHighlighter + OneNoteSelectionEditor + LiveMarkdownEngine)
        string pyHtml = CodeSyntaxHighlighter.HighlightToHtml("def foo(x):\n    return \"hi\" # ok", "python");
        Check(pyHtml.Contains("color:#7719AA") && pyHtml.Contains("color:#0F7B6C") && pyHtml.Contains("color:#8A8A98"),
            "CodeSyntaxHighlighter colors Python keywords, strings, and comments");
        string xssCode = CodeSyntaxHighlighter.HighlightToHtml("<script>alert(1)</script>", "html");
        Check(!xssCode.Contains("<script>") && xssCode.Contains("&lt;script"),
            "CodeSyntaxHighlighter HTML-encodes markup safely");

        Check(!LiveMarkdownEngine.HasLineMarkdownSyntax("今天开了产品需求评审会，讨论了下一步排期。"),
            "LiveMarkdownEngine does not trigger on ordinary Chinese prose");
        Check(LiveMarkdownEngine.HasLineMarkdownSyntax("# 一级标题") &&
              LiveMarkdownEngine.HasLineMarkdownSyntax("- [ ] 完成发布") &&
              LiveMarkdownEngine.HasLineMarkdownSyntax("> [!INFO] 提示内容") &&
              LiveMarkdownEngine.HasLineMarkdownSyntax("```python") &&
              LiveMarkdownEngine.HasLineMarkdownSyntax("使用 **加粗** 和 `code`"),
            "LiveMarkdownEngine recognizes headings, todos, callouts, code fences, and inline markdown");

        bool todoFlag; int hLvl;
        string todoOe = LiveMarkdownEngine.ConvertLineToOeXml("- [x] 已完成任务", out todoFlag, out hLvl);
        Check(todoFlag && todoOe.Contains("one:Tag") && todoOe.Contains("completed=\"true\""),
            "LiveMarkdownEngine converts task list items into native OneNote To-Do Tag XML");

        string h1Oe = LiveMarkdownEngine.ConvertLineToOeXml("# 章节标题", out todoFlag, out hLvl);
        Check(hLvl == 1 && h1Oe.Contains("quickStyleIndex"),
            "LiveMarkdownEngine converts headings into native OneNote QuickStyle heading XML");

        List<string> blockOes = LiveMarkdownEngine.ConvertBlockMarkdownToOeXmls(
            "# 标题\n\n> [!WARNING] 注意事项\n\n```python\ndef test():\n    return 1\n```\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n- [ ] 待办项",
            out todoFlag, out hLvl);
        Check(blockOes.Count == 5 && todoFlag && hLvl == 1 && blockOes[2].Contains("PYTHON") && blockOes[3].Contains("one:Table"),
            "LiveMarkdownEngine converts full Markdown blocks including highlighted code box, callout, table, and todo");

        string samplePageXml = "<one:Page xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/onenote\" ID=\"{P1}\">" +
            "<one:TagDef index=\"0\" name=\"重要\" type=\"0\" symbol=\"13\" fontColor=\"automatic\" highlightColor=\"none\" />" +
            "<one:Outline><one:OEChildren><one:OE objectID=\"{OE1}\" selected=\"partial\"><one:T><![CDATA[# 新章节标题]]></one:T><one:T selected=\"all\"><![CDATA[<span lang=zh-CN></span>]]></one:T></one:OE></one:OEChildren></one:Outline></one:Page>";
        SelectionContext selCtx = OneNoteSelectionEditor.ParseSelectionFromXml("{P1}", samplePageXml);
        Check(selCtx.Ok && selCtx.IsSingleCursor && selCtx.CursorObjectId == "{OE1}" && selCtx.CurrentLineRawText == "# 新章节标题",
            "OneNoteSelectionEditor recognizes Chinese IME <span lang=zh-CN></span> caret run cleanly");

        string replacedXml = OneNoteSelectionEditor.ReplaceOesWithElements(
            samplePageXml, new List<string> { "{OE1}" }, new List<string> { h1Oe, todoOe }, true, true, 1);
        int posTagDef = replacedXml.LastIndexOf("TagDef");
        int posQuickStyle = replacedXml.IndexOf("QuickStyleDef");
        Check(posTagDef > 0 && posQuickStyle > posTagDef,
            "OneNoteSelectionEditor keeps QuickStyleDef strictly after all TagDefs per OneNote 2013 XSD");
        Check(replacedXml.Contains("selected=\"all\"") && replacedXml.Contains("highlightColor=\"none\""),
            "OneNoteSelectionEditor sets selected='all' cursor anchor on trailing blank OE and valid TagDef attributes");

        // 7) v1.0 TOC generation, line merging, and multi-session ChatHistoryStore
        int tocCount;
        string tocCard = OneNoteSelectionEditor.BuildTocCardFromPageXml(replacedXml, delegate(string oid) { return "onenote:test#" + oid; }, out tocCount);
        Check(tocCount == 1 && !string.IsNullOrEmpty(tocCard) && tocCard.Contains("页面目录"),
            "OneNoteSelectionEditor generates clickable Notion-style TOC card from page headings");

        List<string> mergedOes = OneNoteSelectionEditor.MergeBrokenParagraphsToOes("第一行中文断句\n第二行接着写\n\nHello\nworld");
        Check(mergedOes.Count == 2 && mergedOes[0].Contains("第一行中文断句第二行接着写") && mergedOes[1].Contains("Hello world"),
            "MergeBrokenParagraphsToOes joins CJK lines seamlessly and preserves ASCII word spaces");

        ChatHistoryStore histStore = new ChatHistoryStore(Path.Combine(root, "chat_history.json"));
        ChatHistoryFileDto histDto = new ChatHistoryFileDto
        {
            ActiveSessionId = "s1",
            Sessions = new List<ChatHistorySessionDto>
            {
                new ChatHistorySessionDto
                {
                    Id = "s1",
                    Title = ChatHistoryStore.SummarizeTitle("查询 Windows Server 2012 KMS key"),
                    UpdatedTicks = DateTime.Now.Ticks,
                    Messages = new List<ChatHistoryMessageDto>
                    {
                        new ChatHistoryMessageDto { Id = "m1", Role = "user", Content = "2012 key?" },
                        new ChatHistoryMessageDto { Id = "m2", Role = "ai", Content = "XC9B7-NBPP2" }
                    }
                }
            }
        };
        histStore.Save(histDto);
        ChatHistoryFileDto histLoaded = histStore.Load();
        Check(histLoaded.Sessions.Count == 1 && histLoaded.Sessions[0].Messages.Count == 2,
            "ChatHistoryStore persists and reloads multi-session conversations atomically");

        string backupHierarchy = "<Notebooks><Notebook name=\"技术与学习资料\"><Section ID=\"{SEC-WIN}\" name=\"Windows综合\"><Page ID=\"{PG-KMS}\" name=\"KMS 客户端安装程序密钥\" /></Section></Notebook></Notebooks>";
        string resolvedSec = OneNotePageLocator.FindPageId(backupHierarchy, new SourceInfo
        {
            PageHint = "Windows综合 (于 2026-8-31).md",
            RawTitle = "Windows综合 (于 2026-8-31).md",
            Section = "Windows综合 (于 2026-8-31)",
            Notebook = "技术与学习资料"
        });
        Check(resolvedSec == "{SEC-WIN}", "OneNotePageLocator strips backup date suffix '(于 2026-8-31)' to jump directly to the real OneNote section");

        // v1.0.3 全面回归测试：光标保留、MarkDesk 语法、多行代码框、过期任务清理、生命周期与贴靠设置持久化
        string anchorPage = "<?xml version=\"1.0\"?><one:Page xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/onenote\" ID=\"{P1}\">" +
            "<one:Title><one:OE><one:T><![CDATA[Title]]></one:T></one:OE></one:Title>" +
            "<one:Outline objectID=\"{O1}\"><one:OEChildren>" +
            "<one:OE objectID=\"{CURSOR-OE}\" quickStyleIndex=\"4\" spaceBefore=\"8.0\"><one:T selected=\"all\"><![CDATA[旧标题]]></one:T></one:OE>" +
            "</one:OEChildren></one:Outline></one:Page>";

        string afterInsert = OneNoteSelectionEditor.InsertElementsAfterAnchor(
            anchorPage,
            new List<string> { "{CURSOR-OE}" },
            new List<string> { OneNoteSelectionEditor.BuildTableOe(new List<List<string>> { new List<string> { "A", "B" }, new List<string> { "1", "2" } }) },
            true,
            false);
        Check(afterInsert.IndexOf("objectID=\"{CURSOR-OE}\"", StringComparison.Ordinal) >= 0 &&
              afterInsert.IndexOf("<one:Table", StringComparison.Ordinal) > afterInsert.IndexOf("{CURSOR-OE}", StringComparison.Ordinal) &&
              afterInsert.IndexOf("<one:Title", StringComparison.Ordinal) < 0,
            "InsertElementsAfterAnchor preserves cursor objectID, inserts after anchor, and prunes untouched page nodes");

        string afterMutate = OneNoteSelectionEditor.ReplaceOesWithElements(
            anchorPage,
            new List<string> { "{CURSOR-OE}" },
            new List<string> { OneNoteSelectionEditor.BuildBulletOe("列表项") },
            false,
            false,
            0);
        Check(afterMutate.IndexOf("objectID=\"{CURSOR-OE}\"", StringComparison.Ordinal) >= 0 &&
              afterMutate.IndexOf("quickStyleIndex=\"4\"", StringComparison.Ordinal) < 0 &&
              afterMutate.IndexOf("<one:Bullet", StringComparison.Ordinal) >= 0,
            "ReplaceOesWithElements mutates cursor OE in place while clearing stale heading quickStyleIndex");

        string extInline = OneNoteSelectionEditor.FormatInlineRichHtml("==高亮== ++下划线++ [[Ctrl+C]] H~2~O x^2^");
        Check(extInline.IndexOf("#FEF08A", StringComparison.Ordinal) >= 0 &&
              extInline.IndexOf("text-decoration:underline", StringComparison.Ordinal) >= 0 &&
              extInline.IndexOf("Ctrl+C", StringComparison.Ordinal) >= 0 &&
              extInline.IndexOf("<sub>2</sub>", StringComparison.Ordinal) >= 0 &&
              extInline.IndexOf("<sup>2</sup>", StringComparison.Ordinal) >= 0,
            "FormatInlineRichHtml renders MarkDesk extended syntax (highlight, underline, kbd, sub, sup)");

        bool dummyTodo;
        int dummyH;
        string formulaOe = LiveMarkdownEngine.ConvertLineToOeXml("$$E = mc^2$$", out dummyTodo, out dummyH);
        string prettyFormula = OneNoteSelectionEditor.PrettifyLatexToHtml("E = mc^2");
        Check(!string.IsNullOrEmpty(formulaOe) &&
              formulaOe.IndexOf("alignment=\"center\"", StringComparison.Ordinal) >= 0 &&
              formulaOe.IndexOf("<one:Image format=\"png\"><one:Data>", StringComparison.Ordinal) >= 0 &&
              prettyFormula.IndexOf("<i>E</i> = <i>mc</i><sup>2</sup>", StringComparison.Ordinal) >= 0,
            "LiveMarkdownEngine converts $$formula$$ line into centered PNG image and italic inline HTML");
        Check(LiveMarkdownEngine.HasLineMarkdownSyntax("[TOC]") && LiveMarkdownEngine.HasLineMarkdownSyntax("==重点=="),
            "LiveMarkdownEngine recognizes [TOC] and ==highlight== live Enter triggers");

        string multiCode = OneNoteSelectionEditor.BuildCodeBoxOe("line1\nline2\nline3", "python");
        int oeCount = System.Text.RegularExpressions.Regex.Matches(multiCode, "<one:OE>").Count;
        Check(oeCount >= 5, "BuildCodeBoxOe emits separate OE per code line to preserve multi-line breaks");

        OneNoteBridge.WriteRibbonTask(new RibbonAiTaskPayload
        {
            TaskKind = "summary",
            Title = "stale",
            Content = "old content",
            CreatedTicks = DateTime.UtcNow.AddMinutes(-5).Ticks
        });
        Check(OneNoteBridge.ConsumeRibbonTask() == null, "OneNoteBridge discards stale ribbon AI tasks older than 30 seconds");

        SettingsStore lifeStore = new SettingsStore(Path.Combine(root, "lifecycle-settings.json"));
        AppSettings lifeCfg = new AppSettings { DockToOneNote = false, FollowOneNoteLifecycle = false, AutoOpenOneNote = false };
        lifeStore.Save(lifeCfg);
        AppSettings lifeReload = lifeStore.Load();
        Check(!lifeReload.DockToOneNote && !lifeReload.FollowOneNoteLifecycle && !lifeReload.AutoOpenOneNote,
            "SettingsStore persists DockToOneNote, FollowOneNoteLifecycle, and AutoOpenOneNote independently");

        // 多屏异构 DPI 与左右双侧磁吸回归测试
        System.Drawing.Rectangle extRaw = new System.Drawing.Rectangle(2200, 80, 1200, 900);
        System.Drawing.Rectangle extDwmPhysical = new System.Drawing.Rectangle(3250, 80, 1200, 900);
        System.Drawing.Rectangle extWork = new System.Drawing.Rectangle(2133, 0, 2560, 1392);
        System.Drawing.Rectangle resolvedMixed = OneNoteDockTracker.ResolveConsistentVisibleBounds(extRaw, extDwmPhysical, true, false, extWork, 7);
        Check(resolvedMixed.Left == 2207 && resolvedMixed.Right == 3393 && resolvedMixed.Top == 80,
            "OneNoteDockTracker rejects mismatched physical DWM coords on mixed-DPI extended monitor");

        System.Drawing.Rectangle sameRaw = new System.Drawing.Rectangle(100, 50, 1000, 800);
        System.Drawing.Rectangle sameDwm = new System.Drawing.Rectangle(107, 50, 986, 793);
        System.Drawing.Rectangle resolvedSame = OneNoteDockTracker.ResolveConsistentVisibleBounds(sameRaw, sameDwm, true, false, new System.Drawing.Rectangle(0, 0, 1829, 1095), 7);
        Check(resolvedSame == sameDwm, "OneNoteDockTracker preserves exact DWM frame on same-DPI primary monitor");

        DockSide snapSide;
        bool snappedRight = OneNoteDockTracker.TryDetectMagneticSnap(
            new System.Drawing.Rectangle(3420, 100, 420, 760), resolvedMixed, 56, out snapSide);
        Check(snappedRight && snapSide == DockSide.Right, "OneNoteDockTracker triggers magnetic snap on OneNote right edge");

        bool snappedLeft = OneNoteDockTracker.TryDetectMagneticSnap(
            new System.Drawing.Rectangle(1770, 100, 420, 760), resolvedMixed, 56, out snapSide);
        Check(snappedLeft && snapSide == DockSide.Left, "OneNoteDockTracker triggers magnetic snap on OneNote left edge");

        bool snappedFar = OneNoteDockTracker.TryDetectMagneticSnap(
            new System.Drawing.Rectangle(3600, 100, 420, 760), resolvedMixed, 56, out snapSide);
        Check(!snappedFar, "OneNoteDockTracker does not snap when panel is dragged clearly away");

        System.Drawing.Rectangle dockedLeft = OneNoteDockTracker.ComputeDockedBounds(true, resolvedMixed, false, new System.Drawing.Rectangle(1500, 0, 2560, 1392), 420, DockSide.Left);
        Check(dockedLeft.Right == resolvedMixed.Left && dockedLeft.Width == 420,
            "OneNoteDockTracker ComputeDockedBounds docks flush to OneNote left edge");

        // 商业化通用适配回归测试：避开 8080 端口 + 本机回环绕过代理 + 动态空闲端口探测
        AppSettings legacyPort = new AppSettings { EngineBaseUrl = "http://127.0.0.1:8080", EnginePortMigrated = false };
        legacyPort.Normalize();
        Check(legacyPort.EngineBaseUrl == "http://127.0.0.1:18680",
            "AppSettings migrates legacy default 8080 engine port to conflict-free 18680");

        AppSettings customPort = new AppSettings { EngineBaseUrl = "http://192.168.1.50:9000", EnginePortMigrated = false };
        customPort.Normalize();
        Check(customPort.EngineBaseUrl == "http://192.168.1.50:9000",
            "AppSettings preserves explicit custom engine URL during port migration");

        System.Net.HttpWebRequest localReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create("http://127.0.0.1:18680/api/v1/auth/config");
        localReq.Proxy = new System.Net.WebProxy("http://127.0.0.1:7890");
        AppSettings.ApplyLoopbackNoProxy(localReq);
        Check(localReq.Proxy == null, "ApplyLoopbackNoProxy strips system proxy for loopback requests");

        System.Net.HttpWebRequest cloudReq = (System.Net.HttpWebRequest)System.Net.WebRequest.Create("https://api.deepseek.com/v1/models");
        System.Net.WebProxy fakeProxy = new System.Net.WebProxy("http://127.0.0.1:7890");
        cloudReq.Proxy = fakeProxy;
        AppSettings.ApplyLoopbackNoProxy(cloudReq);
        Check(cloudReq.Proxy == fakeProxy, "ApplyLoopbackNoProxy preserves system proxy for cloud LLM requests");

        string noProxy = EngineManager.AddLoopbackToNoProxy("corp.local");
        Check(noProxy.IndexOf("127.0.0.1", StringComparison.Ordinal) >= 0 &&
              noProxy.IndexOf("localhost", StringComparison.OrdinalIgnoreCase) >= 0 &&
              noProxy.IndexOf("corp.local", StringComparison.OrdinalIgnoreCase) >= 0,
            "EngineManager.AddLoopbackToNoProxy appends loopback hosts while preserving existing NO_PROXY");

        System.Net.Sockets.TcpListener occupied = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
        occupied.Start();
        try
        {
            int busyPort = ((System.Net.IPEndPoint)occupied.LocalEndpoint).Port;
            int picked = AppSettings.FindFreeLoopbackPort(busyPort, 20);
            Check(picked != busyPort && !AppSettings.IsLoopbackPortInUse(picked),
                "FindFreeLoopbackPort automatically skips occupied port and returns an available loopback port");
        }
        finally { occupied.Stop(); }

        // P1 / P2 商业化适配回归测试：脱敏诊断包、主题持久化、AVX2 检测、加载项健康自检
        string rawSecretLog = "Authorization: Bearer eyJhbGciOi123456789\n{\"LlmApiKey\":\"sk-supersecret12345\",\"JwtSecret\":\"myjwtsecret999\",\"AdminPassword\":\"Pass123!\"}\n--- XML (500 chars) ---\n<one:Page><one:T>机密笔记正文</one:T></one:Page>";
        string sanitized = DiagnosticsExporter.SanitizeText(rawSecretLog);
        Check(sanitized.IndexOf("sk-supersecret", StringComparison.Ordinal) < 0 &&
              sanitized.IndexOf("eyJhbGciOi", StringComparison.Ordinal) < 0 &&
              sanitized.IndexOf("myjwtsecret999", StringComparison.Ordinal) < 0 &&
              sanitized.IndexOf("Pass123!", StringComparison.Ordinal) < 0 &&
              sanitized.IndexOf("机密笔记正文", StringComparison.Ordinal) < 0 &&
              sanitized.IndexOf("***REDACTED***", StringComparison.Ordinal) >= 0,
            "DiagnosticsExporter.SanitizeText strips API keys, JWT/passwords, Bearer tokens, and raw user note XML");

        string diagZip = Path.Combine(root, "diag-test.zip");
        AppSettings diagCfg = new AppSettings { LlmApiKey = "sk-live-secret-99999", JwtSecret = "jwt-hidden-abc", UiTheme = "dark" };
        DiagnosticsExporter.ExportZip(diagCfg, diagZip);
        Check(File.Exists(diagZip) && new FileInfo(diagZip).Length > 100,
            "DiagnosticsExporter.ExportZip creates a valid diagnostic zip archive");
        using (System.IO.Compression.ZipArchive za = System.IO.Compression.ZipFile.OpenRead(diagZip))
        {
            System.IO.Compression.ZipArchiveEntry se = za.GetEntry("settings-redacted.json");
            System.IO.Compression.ZipArchiveEntry sys = za.GetEntry("system-info.txt");
            string seText = "";
            if (se != null) using (StreamReader sr = new StreamReader(se.Open(), Encoding.UTF8)) seText = sr.ReadToEnd();
            Check(se != null && sys != null && seText.IndexOf("sk-live-secret", StringComparison.Ordinal) < 0 && seText.IndexOf("jwt-hidden", StringComparison.Ordinal) < 0,
                "DiagnosticsExporter zip contains system-info.txt and fully redacted settings-redacted.json");
        }

        AppSettings themeCfg = new AppSettings { UiTheme = "invalid-mode" };
        themeCfg.Normalize();
        Check(themeCfg.UiTheme == "system", "AppSettings.Normalize falls back invalid UiTheme to 'system'");
        SettingsStore themeStore = new SettingsStore(Path.Combine(root, "theme-settings.json"));
        themeCfg.UiTheme = "dark";
        themeStore.Save(themeCfg);
        Check(themeStore.Load().UiTheme == "dark", "SettingsStore persists dark/light/system UiTheme cleanly");

        OneNoteAddinHealth.LiveComProbeOverride = delegate { return ""; };
        AddinHealthReport healthRep = null;
        try { healthRep = OneNoteAddinHealth.Check(); }
        finally { OneNoteAddinHealth.LiveComProbeOverride = null; }
        Check(healthRep != null && !string.IsNullOrEmpty(healthRep.Summary),
            "OneNoteAddinHealth.Check completes cleanly and produces structured summary");

        // 单页直连 LLM SSE 端到端回归测试（Mock OpenAI HTTP Server，复现 JavaScriptSerializer ArrayList 场景）
        System.Net.Sockets.TcpListener portProbe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
        portProbe.Start();
        int mockPort = ((System.Net.IPEndPoint)portProbe.LocalEndpoint).Port;
        portProbe.Stop();

        string prefix = "http://127.0.0.1:" + mockPort + "/";
        using (System.Net.HttpListener listener = new System.Net.HttpListener())
        {
            listener.Prefixes.Add(prefix);
            listener.Start();
            System.Threading.Tasks.Task serverTask = System.Threading.Tasks.Task.Run(delegate
            {
                for (int c = 0; c < 3; c++)
                {
                    System.Net.HttpListenerContext ctx = listener.GetContext();
                    string mode = ctx.Request.QueryString["mode"] ?? "sse";
                    ctx.Response.ContentEncoding = Encoding.UTF8;
                    if (mode == "sse")
                    {
                        ctx.Response.ContentType = "text/event-stream; charset=utf-8";
                        byte[] b = Encoding.UTF8.GetBytes(
                            "data: {\"id\":\"1\",\"choices\":[{\"delta\":{\"content\":\"### 核心结论\\n\"}}]}\n\n" +
                            "data: {\"id\":\"2\",\"choices\":[{\"delta\":{\"content\":\"- KMS 客户端密钥已整理\"}}]}\n\n" +
                            "data: [DONE]\n\n");
                        ctx.Response.OutputStream.Write(b, 0, b.Length);
                    }
                    else if (mode == "nonstream")
                    {
                        ctx.Response.ContentType = "application/json; charset=utf-8";
                        byte[] b = Encoding.UTF8.GetBytes(
                            "{\"choices\":[{\"message\":{\"content\":\"非流式汇总完成\"}}]}");
                        ctx.Response.OutputStream.Write(b, 0, b.Length);
                    }
                    else
                    {
                        ctx.Response.StatusCode = 401;
                        ctx.Response.ContentType = "application/json; charset=utf-8";
                        byte[] b = Encoding.UTF8.GetBytes("{\"error\":{\"message\":\"Invalid API key provided\"}}");
                        ctx.Response.OutputStream.Write(b, 0, b.Length);
                    }
                    ctx.Response.Close();
                }
            });

            StringBuilder sseAcc = new StringBuilder();
            string err1 = DirectLlmSseParser.StreamOpenAiCompatible(
                prefix + "v1/chat/completions?mode=sse", "sk-test", "deepseek-chat", "sys", "usr",
                delegate(string delta) { sseAcc.Append(delta); }, CancellationToken.None);
            Check(string.IsNullOrEmpty(err1) && sseAcc.ToString() == "### 核心结论\n- KMS 客户端密钥已整理",
                "DirectLlmSseParser.StreamOpenAiCompatible parses ArrayList choices from live OpenAI SSE stream cleanly");

            StringBuilder nonAcc = new StringBuilder();
            string err2 = DirectLlmSseParser.StreamOpenAiCompatible(
                prefix + "v1/chat/completions?mode=nonstream", "sk-test", "deepseek-chat", "sys", "usr",
                delegate(string delta) { nonAcc.Append(delta); }, CancellationToken.None);
            Check(string.IsNullOrEmpty(err2) && nonAcc.ToString() == "非流式汇总完成",
                "DirectLlmSseParser.StreamOpenAiCompatible supports non-streaming message.content JSON fallback");

            StringBuilder errAcc = new StringBuilder();
            string err3 = DirectLlmSseParser.StreamOpenAiCompatible(
                prefix + "v1/chat/completions?mode=err", "sk-bad", "deepseek-chat", "sys", "usr",
                delegate(string delta) { errAcc.Append(delta); }, CancellationToken.None);
            Check(!string.IsNullOrEmpty(err3) && err3.IndexOf("Invalid API key provided", StringComparison.Ordinal) >= 0,
                "DirectLlmSseParser.StreamOpenAiCompatible surfaces server error.message clearly");

            serverTask.Wait(5000);
        }
    }

    public static int Main()
    {
        string root = Path.Combine(Path.GetTempPath(), "NoteRAG-CoreTests-" + Guid.NewGuid().ToString("N"));
        try
        {
            Directory.CreateDirectory(root);
            TestSourceResolution(root);
            TestSourceNavigationFallback();
            TestMarkdownConversion();
            TestDeepSeekModelMigration();
            TestEmbeddingConfigurationGuard();
            TestLocalEmbeddingSsrfAllowlist();
            TestLegacyEmbeddingSettingsMigration();
            TestSse();
            TestChatGrounding();
            TestChatRequestBodyIsValidJson();
            TestSettingsPersistence(root);
            TestLocalNoteSearch(root);
            TestKnowledgeSearchResponse();
            TestIngestScan(root);
            TestModelRegistrationHttpError();
            TestIncrementalIndex(root);
            TestLoginServerErrorDoesNotRegister();
            TestLoginBadCredentialsAreExplained();
            TestChatCancellation();
            TestModelConnectionDiagnostics();
            TestPhase2And3Features(root);
            TestKbStateMachineAndNavBridge(root);
            Console.WriteLine("CORE_TESTS_PASS=" + _passed);
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.ToString());
            return 1;
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    private static void TestKbStateMachineAndNavBridge(string root)
    {
        // P0-2: 知识库单一状态机流转（Indexing 不得被 Error 覆盖；Ready 清空错误；数字口径明确解释）
        KbStateMachine sm = new KbStateMachine();
        sm.BeginIndexing("正在扫描笔记…");

        KnowledgeStatsResult transientUnreachable = new KnowledgeStatsResult
        {
            EngineReachable = false,
            LocalPages = 635,
            Notebooks = 4,
            Hint = "暂时读不到引擎里的知识库（引擎可能还在启动）。稍后会自动重试。"
        };
        sm.ApplyStats(transientUnreachable, true, false);
        sm.UpdateIndexingProgress(372, 635, "正在入库 372/635 篇：Windows综合.md", -1, 372);
        KbUiSnapshot mid = sm.BuildSnapshot();
        Check(mid.Phase == KbUiPhase.Indexing && mid.ShowProgress && mid.SyncButtonDisabled &&
              mid.ProgressPercent > 50 && mid.StatusLine.IndexOf("暂时读不到", StringComparison.Ordinal) < 0 &&
              mid.PillText == "同步中 372/635",
            "KbStateMachine suppresses transient error hints during Indexing and reflects real progress/pill");

        DateTime completedTime = new DateTime(2026, 11, 30, 13, 30, 0);
        sm.CompleteIndexing(completedTime, "同步完成：新增 12 篇（共 635 篇）", 411, true);
        KnowledgeStatsResult readyStats = new KnowledgeStatsResult
        {
            EngineReachable = true,
            IndexedDocs = 314,
            LocalPages = 635,
            Notebooks = 4,
            LastIndex = completedTime,
            Items = new List<KbNotebook>
            {
                new KbNotebook { Name = "工作文档", Pages = 176, IndexedPages = 100, Status = "待增量同步" },
                new KbNotebook { Name = "快速笔记", Pages = 1, IndexedPages = 1, Status = "已索引" }
            }
        };
        sm.ApplyStats(readyStats, true, false);
        KbUiSnapshot ready = sm.BuildSnapshot();
        Check(ready.Phase == KbUiPhase.Ready && !ready.ShowProgress && !ready.SyncButtonDisabled &&
              ready.SyncButtonText == "🔄 一键增量同步" &&
              ready.StatusLine.IndexOf("暂时读不到", StringComparison.Ordinal) < 0 &&
              ready.PillText == "314 篇就绪" &&
              ready.SubMetaText.IndexOf("引擎已入库", StringComparison.Ordinal) >= 0 &&
              ready.SubMetaText.IndexOf("本地导出 635 篇", StringComparison.Ordinal) >= 0 &&
              ready.Notebooks.Count == 2 && ready.Notebooks[0].Indexed == 100 && ready.Notebooks[0].Total == 176,
            "KbStateMachine Indexing->Ready clears Error text, restores controls, syncs pill, and reconciles counts");

        sm.BeginIndexing("重启同步…");
        sm.CancelIndexing("已取消本次同步", true);
        KbUiSnapshot cancelled = sm.BuildSnapshot();
        Check(!cancelled.ShowProgress && !cancelled.SyncButtonDisabled && cancelled.SyncButtonText == "🔄 一键增量同步",
            "KbStateMachine CancelIndexing restores button and hides progress bar");

        // P1-5: 跨进程 Ribbon 导航请求一次消费即销毁（隔离路径，避免污染真实用户 ribbon_nav.log）
        OneNoteBridge.RibbonNavFilePathOverride = Path.Combine(root, "test_ribbon_nav.txt");
        OneNoteBridge.NavLogPathOverride = Path.Combine(root, "test_ribbon_nav.log");
        try
        {
            OneNoteBridge.WriteNavigationRequest("settings");
            Check(OneNoteBridge.ConsumeNavigationRequest() == "settings" && OneNoteBridge.ConsumeNavigationRequest() == "",
                "OneNoteBridge consumes navigation request once cleanly");
        }
        finally
        {
            OneNoteBridge.RibbonNavFilePathOverride = null;
            OneNoteBridge.NavLogPathOverride = null;
        }

        // R2: 稳定 PageId 反查（兼容全分区导出 (于 YYYY-MM-DD).md）、回收站去重、局部直达不触发 COM 兜底、自检真实探测 TypeLib
        OneNotePageMap r2Map = new OneNotePageMap(Path.Combine(root, "r2_page_map.json"));
        r2Map.Upsert(new PageMapEntry
        {
            RelPath = "技术与学习资料/docker/镜像分层.md",
            PageId = "{PG-DOCKER-1}",
            SectionId = "{SEC-DOCKER-1}",
            Notebook = "技术与学习资料",
            Section = "docker",
            Title = "镜像分层"
        });
        SourceResolver r2Resolver = new SourceResolver(Path.Combine(root, "notes_r2"));
        SourceInfo resolvedSec = r2Resolver.Resolve(new ChatReference
        {
            FileName = "技术与学习资料/docker (于 2026-9-2).md",
            Title = "docker (于 2026-9-2)"
        }, "", r2Map);
        Check(resolvedSec.PageId == "{SEC-DOCKER-1}",
            "SourceResolver attaches stable SectionId/PageId for section backup filenames like docker (于 2026-9-2).md");

        string xmlWithRecycleBin =
            "<one:Notebooks xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/onenote\">" +
            "<one:Notebook name=\"技术与学习资料\" ID=\"{NB-1}\">" +
            "<one:Section name=\"已删除的页面\" ID=\"{DEL-1}\" isRecycleBin=\"true\" isDeletedPages=\"true\">" +
            "<one:Page name=\"docker\" ID=\"{PG-OLD}\" isInRecycleBin=\"true\"/>" +
            "</one:Section>" +
            "<one:Section name=\"docker\" ID=\"{SEC-ACTIVE}\"/>" +
            "</one:Notebook></one:Notebooks>";
        string foundId = OneNotePageLocator.FindPageId(xmlWithRecycleBin, new SourceInfo
        {
            PageHint = "docker (于 2026-9-2)",
            Section = "docker (于 2026-9-2)",
            Notebook = "技术与学习资料"
        });
        Check(foundId == "{SEC-ACTIVE}",
            "OneNotePageLocator skips RecycleBin nodes and resolves active section cleanly");

        bool comFallbackCalled = false;
        bool dispatched = SourceNavigationDispatcher.Execute(
            new SourceInfo { PageId = "{PG-DOCKER-1}", PageHint = "镜像分层" },
            delegate(SourceInfo s) { return s.PageId == "{PG-DOCKER-1}" ? "" : "miss"; },
            delegate { comFallbackCalled = true; return "bridge-unused"; },
            delegate { comFallbackCalled = true; return false; });
        Check(dispatched && !comFallbackCalled,
            "SourceInfo with stable PageId succeeds via local path and never invokes COM fallback");

        OneNoteAddinHealth.TypeLibLoadProbeOverride = delegate { return unchecked((int)0x8002801D); };
        OneNoteAddinHealth.LiveComProbeOverride = delegate { return ""; };
        try
        {
            AddinHealthReport brokenTypeLib = OneNoteAddinHealth.Check();
            Check(!brokenTypeLib.Ok && !brokenTypeLib.TypeLibWin64Ok &&
                  brokenTypeLib.Summary.IndexOf("0x8002801D", StringComparison.OrdinalIgnoreCase) >= 0 &&
                  brokenTypeLib.Summary.IndexOf("全部正常", StringComparison.Ordinal) < 0,
                "OneNoteAddinHealth reports TypeLib HRESULT 0x8002801D instead of false healthy summary");
        }
        finally
        {
            OneNoteAddinHealth.TypeLibLoadProbeOverride = null;
            OneNoteAddinHealth.LiveComProbeOverride = null;
        }

        OneNoteAddinHealth.TypeLibLoadProbeOverride = delegate { return 0; };
        OneNoteAddinHealth.LiveComProbeOverride = delegate { return "simulated COM GetHierarchy timeout"; };
        try
        {
            AddinHealthReport brokenCom = OneNoteAddinHealth.Check();
            Check(!brokenCom.Ok && !brokenCom.ComLiveOk &&
                  brokenCom.Summary.IndexOf("simulated COM GetHierarchy timeout", StringComparison.Ordinal) >= 0,
                "OneNoteAddinHealth reports live COM failure instead of false healthy summary");
        }
        finally
        {
            OneNoteAddinHealth.TypeLibLoadProbeOverride = null;
            OneNoteAddinHealth.LiveComProbeOverride = null;
        }

        string secName = OneNoteComService.ExtractHierarchyNodeName(
            "<one:Section xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/onenote\" name=\"EXCHANGE2010\" ID=\"{S-1}\" />");
        string wrappedNbName = OneNoteComService.ExtractHierarchyNodeName(
            "<one:Notebooks xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/onenote\"><one:Notebook name=\"工作文档\" ID=\"{N-1}\" /></one:Notebooks>");
        Check(secName == "EXCHANGE2010" && wrappedNbName == "工作文档",
            "OneNoteComService.ExtractHierarchyNodeName parses section and notebook hierarchy names for breadcrumb");

        // N1a: 旧配置 JSON 缺失 BundledBgeMigrated 时保留 Qwen3-Embedding-0.6B，且口令迁移/轮换保持 KnowledgeBaseId 不变
        string n1Dir = Path.Combine(root, "n1_legacy_qwen");
        Directory.CreateDirectory(n1Dir);
        File.WriteAllText(Path.Combine(n1Dir, "settings.json"),
            "{\"UseLocalEmbedding\":true,\"EmbeddingModel\":\"Qwen3-Embedding-0.6B\",\"EmbeddingDimension\":1024,\"AdminPassword\":\"Admin12345\",\"LlmApiKey\":\"sk-legacy\"}",
            Encoding.UTF8);
        StateStore n1State = new StateStore(n1Dir);
        n1State.KnowledgeBaseId = "ca38f13d-ef13-42cc-9da5-b8e3de2ef119";
        n1State.Save();
        SettingsStore n1Store = new SettingsStore(n1Dir);
        AppSettings n1Loaded = n1Store.Load();
        string rotNoticeN1;
        bool n1Rotated = n1Store.TryRotateLegacyAdminPassword(n1Loaded, n1State.LegacyAdminPasswordRotated,
            delegate { return true; }, out rotNoticeN1);
        n1State.Load();
        Check(n1Store.MigratedOnLoad && n1Rotated &&
              n1Loaded.EmbeddingModel == "Qwen3-Embedding-0.6B" && n1Loaded.EmbeddingDimension == 1024 &&
              n1State.KnowledgeBaseId == "ca38f13d-ef13-42cc-9da5-b8e3de2ef119",
            "Legacy Qwen3 config preserves embedding model and KnowledgeBaseId across DPAPI migration and password rotation");

        // N1b: 引擎返回 0 篇但本地已有导出页面时，状态机严禁标记 Ready 终态或显示 未入库
        KbStateMachine zeroGuardSm = new KbStateMachine();
        KnowledgeStatsResult zeroWithLocal = new KnowledgeStatsResult
        {
            EngineReachable = true,
            IndexedDocs = 0,
            LocalPages = 635,
            Notebooks = 4,
            PopulatedSiblingKbId = "ca38f13d-ef13-42cc-9da5-b8e3de2ef119",
            PopulatedSiblingKbName = "NoteRAG-OneNote · Qwen3-Embedding-0.6B",
            PopulatedSiblingDocs = 638,
            Items = new List<KbNotebook>
            {
                new KbNotebook { Name = "工作文档", Pages = 176, IndexedPages = -1, Status = "统计待刷新" }
            }
        };
        zeroGuardSm.ApplyStats(zeroWithLocal, true, false);
        KbUiSnapshot zeroSnap = zeroGuardSm.BuildSnapshot();
        Check(zeroSnap.Phase == KbUiPhase.Error &&
              zeroSnap.PillText.IndexOf("待刷新", StringComparison.Ordinal) >= 0 &&
              zeroSnap.PillText.IndexOf("0 篇就绪", StringComparison.Ordinal) < 0 &&
              zeroSnap.Notebooks.Count == 1 && zeroSnap.Notebooks[0].Status == "统计待刷新",
            "KbStateMachine refuses to mark 0 engine docs as Ready when local exported pages exist");

        // N2: 保存设置失败时写可观测日志并返回可见错误提示，不静默吞异常
        string n2Dir = Path.Combine(root, "n2_save_err");
        Directory.CreateDirectory(n2Dir);
        Directory.CreateDirectory(Path.Combine(n2Dir, "settings.json"));
        string n2Log = Path.Combine(root, "n2_settings_save.log");
        SettingsStore.SettingsSaveLogPathOverride = n2Log;
        try
        {
            string p1, p2, k1, errOut;
            bool u1;
            Dictionary<string, object> savePayload = new Dictionary<string, object>
            {
                { "llmApiKey", "sk-test-n2" },
                { "chatModel", "deepseek-flash" }
            };
            bool saveOk = SettingsStore.TryApplyAndSaveWebSettings(
                savePayload, new AppSettings(), new SettingsStore(n2Dir),
                LocalEmbeddingSetup.DefaultBundledModelName, LocalEmbeddingSetup.QwenModelName,
                null, out p1, out p2, out u1, out k1, out errOut);
            string logBody = File.Exists(n2Log) ? File.ReadAllText(n2Log, Encoding.UTF8) : "";
            Check(!saveOk && !string.IsNullOrEmpty(errOut) && errOut.IndexOf("保存失败", StringComparison.Ordinal) >= 0 &&
                  logBody.IndexOf("SaveSettingsFromWeb start", StringComparison.Ordinal) >= 0 &&
                  logBody.IndexOf("Store.Save ERROR", StringComparison.Ordinal) >= 0,
                "SettingsStore.TryApplyAndSaveWebSettings logs failure and surfaces visible save error");
        }
        finally
        {
            SettingsStore.SettingsSaveLogPathOverride = null;
        }

        // N3: WebView2 就绪前默认 chat 不得覆盖待切往的 settings 标签，显式 kb 可覆盖
        Check(OneNoteBridge.MergePendingTab("settings", "chat") == "settings" &&
              OneNoteBridge.MergePendingTab("settings", "kb") == "kb" &&
              OneNoteBridge.MergePendingTab(null, "settings") == "settings",
            "OneNoteBridge.MergePendingTab preserves pending settings tab against default chat override");

        // 面包屑分区兜底：PageId 变化或新页面共享分区 GUID 前缀时仍能还原分区名与笔记本名
        OneNotePageMap bcMap = new OneNotePageMap(Path.Combine(root, "bc_page_map.json"));
        bcMap.Upsert(new PageMapEntry
        {
            RelPath = "工作文档/新场景/项目AI方案.md",
            PageId = "{9496D2F8-9ABC-0245-1D70-9941F2A5A15F}{1}{E1819}",
            SectionId = "{9496D2F8-9ABC-0245-1D70-9941F2A5A15F}{1}{B0}",
            Notebook = "工作文档",
            Section = "新场景",
            Title = "项目AI方案"
        });
        PageMapEntry bcByTitle = bcMap.ResolveBreadcrumbFallback("{770B5445-6A68-07D4-1BEB-E1DB16E39496}{1}{E1851}", "项目AI方案");
        PageMapEntry bcByPrefix = bcMap.ResolveBreadcrumbFallback("{9496D2F8-9ABC-0245-1D70-9941F2A5A15F}{1}{NEWPG}", "新建临时页");
        Check(bcByTitle != null && bcByTitle.Section == "新场景" && bcByTitle.Notebook == "工作文档" &&
              bcByPrefix != null && bcByPrefix.Section == "新场景",
            "OneNotePageMap.ResolveBreadcrumbFallback resolves section and notebook via title or section GUID prefix");

        Check(!OneNoteDockTracker.ShouldLaunchNewOneNoteProcess(true) &&
              OneNoteDockTracker.ShouldLaunchNewOneNoteProcess(false) &&
              !OneNoteDockTracker.ActivateOneNoteWindow(IntPtr.Zero, false),
            "OneNoteDockTracker reuses existing OneNote window and guards invalid window handle");

        // 在线更新（对齐 ChatXterm GitHub Release 模式）
        Check(UpdateService.CompareVersion("1.0.1", "1.0.0") > 0 &&
              UpdateService.CompareVersion("v1.0.0", "1.0.0") == 0 &&
              UpdateService.CompareVersion("0.9.9", "1.0.0") < 0,
            "UpdateService.CompareVersion handles semver and leading v prefix cleanly");
        Check(UpdateService.IsTrustedDownloadUrl("https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.1/NoteRAG-Setup-1.0.1-FreeBeta.exe") &&
              UpdateService.IsTrustedDownloadUrl("https://objects.githubusercontent.com/some/file.exe") &&
              !UpdateService.IsTrustedDownloadUrl("http://github.com/kalen2482/NoteRAG-Releases/a.exe") &&
              !UpdateService.IsTrustedDownloadUrl("https://evil.example.com/NoteRAG-Setup.exe"),
            "UpdateService.IsTrustedDownloadUrl allows only HTTPS GitHub release hosts");

        string sampleRelJson = "{\"tag_name\":\"v1.2.0\",\"html_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/tag/v1.2.0\",\"body\":\"Bug fixes\",\"assets\":[{\"name\":\"SHA256SUMS.txt\",\"browser_download_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.2.0/SHA256SUMS.txt\"},{\"name\":\"NoteRAG-Setup-1.2.0-FreeBeta.exe\",\"browser_download_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.2.0/NoteRAG-Setup-1.2.0-FreeBeta.exe\"}]}";
        GitHubReleaseInfo parsedRel = UpdateService.ParseLatestReleaseJson("kalen2482/NoteRAG-Releases", "1.0.0", sampleRelJson);
        Check(parsedRel.Available && parsedRel.LatestVersion == "1.2.0" &&
              parsedRel.AssetName == "NoteRAG-Setup-1.2.0-FreeBeta.exe" &&
              !string.IsNullOrEmpty(parsedRel.Sha256AssetUrl),
            "UpdateService.ParseLatestReleaseJson extracts exe asset, checksum file, and update availability");

        string dummyHash = "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef";
        string sampleSums = dummyHash + "  NoteRAG-Setup-1.2.0-FreeBeta.exe\n";
        Check(UpdateService.VerifySha256FromSumsText(sampleSums, "NoteRAG-Setup-1.2.0-FreeBeta.exe", dummyHash) &&
              !UpdateService.VerifySha256FromSumsText(sampleSums, "NoteRAG-Setup-1.2.0-FreeBeta.exe", "ffffffff"),
            "UpdateService.VerifySha256FromSumsText enforces exact SHA-256 verification");

        Check(OneNoteAddinHealth.StripTypeLibResourceSuffix(@"C:\Program Files\Microsoft Office\Root\Office16\ONENOTE.EXE\3") ==
              @"C:\Program Files\Microsoft Office\Root\Office16\ONENOTE.EXE" &&
              OneNoteAddinHealth.StripTypeLibResourceSuffix(" \"C:\\Office\\ONENOTE.EXE\\12\" ") ==
              @"C:\Office\ONENOTE.EXE" &&
              OneNoteAddinHealth.StripTypeLibResourceSuffix(@"C:\Office\onint.tlb") ==
              @"C:\Office\onint.tlb",
            "OneNoteAddinHealth.StripTypeLibResourceSuffix strips Click-to-Run resource ID suffix safely");

        // 引擎数据目录可写探测与 %LOCALAPPDATA% 自动兜底（修复受限目录退出码 2）
        string engTestWritable = Path.Combine(root, "eng_writable");
        Directory.CreateDirectory(engTestWritable);
        string blockedFileAsDir = Path.Combine(root, "not_a_dir_marker.txt");
        File.WriteAllText(blockedFileAsDir, "lock");
        Check(EngineManager.IsDirectoryWritable(engTestWritable) &&
              !EngineManager.IsDirectoryWritable(blockedFileAsDir) &&
              !EngineManager.IsDirectoryWritable(""),
            "EngineManager.IsDirectoryWritable validates writable vs file-blocked directories");

        string localFallbackRoot = Path.Combine(root, "local_app_data");
        string resolvedDb1, resolvedStorage1;
        bool fellBack1;
        string chosen1 = EngineManager.ResolveWritableDataDir(engTestWritable, localFallbackRoot, out resolvedDb1, out resolvedStorage1, out fellBack1);
        Check(!fellBack1 &&
              chosen1 == Path.Combine(engTestWritable, "data") &&
              resolvedDb1 == Path.Combine(Path.Combine(engTestWritable, "data"), "noterag.db") &&
              resolvedStorage1 == Path.Combine(chosen1, "files") &&
              Directory.Exists(resolvedStorage1),
            "EngineManager.ResolveWritableDataDir keeps install data dir when writable and prepares LOCAL_STORAGE_BASE_DIR");

        string resolvedDb2, resolvedStorage2;
        bool fellBack2;
        string chosen2 = EngineManager.ResolveWritableDataDir(blockedFileAsDir, localFallbackRoot, out resolvedDb2, out resolvedStorage2, out fellBack2);
        Check(fellBack2 &&
              chosen2 == Path.Combine(localFallbackRoot, "engine-data") &&
              resolvedDb2 == Path.Combine(chosen2, "noterag.db") &&
              resolvedStorage2 == Path.Combine(chosen2, "files") &&
              Directory.Exists(resolvedStorage2),
            "EngineManager.ResolveWritableDataDir falls back to LocalAppData engine-data when install dir is unwritable");

        File.WriteAllText(resolvedDb2, "dummy-sqlite");
        string resolvedDb3, resolvedStorage3;
        bool fellBack3;
        string chosen3 = EngineManager.ResolveWritableDataDir(engTestWritable, localFallbackRoot, out resolvedDb3, out resolvedStorage3, out fellBack3);
        Check(fellBack3 && resolvedDb3 == resolvedDb2 && chosen3 == chosen2,
            "EngineManager.ResolveWritableDataDir preserves existing fallback DB on subsequent runs");

        // Go 引擎 panic / stderr 摘要提取（跳过 goroutine 栈帧，脱敏）
        string[] sampleErrLines = new string[]
        {
            "[ERR] panic: failed to create SQLite data directory: Access is denied",
            "[ERR] ",
            "[ERR] goroutine 1 [running]:",
            "[ERR] main.main()"
        };
        string concise = EngineManager.ExtractConciseFailureReason(sampleErrLines);
        Check(concise.IndexOf("panic: failed to create SQLite", StringComparison.Ordinal) >= 0 &&
              concise.IndexOf("goroutine", StringComparison.Ordinal) < 0,
            "EngineManager.ExtractConciseFailureReason extracts panic root cause without goroutine stack noise");

        // 脱敏规则与一键诊断报告完整性 + 零敏感信息校验
        string rawDirty = "JWT_SECRET=mySuperJwt123 SYSTEM_AES_KEY=1234567890abcdef OPENAI_API_KEY=sk-testSecret9999 Bearer abcdef123456 <one:Page>私密笔记本正文</one:Page>";
        string cleanText = DiagnosticsExporter.SanitizeText(rawDirty);
        Check(cleanText.IndexOf("mySuperJwt123", StringComparison.Ordinal) < 0 &&
              cleanText.IndexOf("1234567890abcdef", StringComparison.Ordinal) < 0 &&
              cleanText.IndexOf("sk-testSecret9999", StringComparison.Ordinal) < 0 &&
              cleanText.IndexOf("abcdef123456", StringComparison.Ordinal) < 0 &&
              cleanText.IndexOf("私密笔记本正文", StringComparison.Ordinal) < 0 &&
              cleanText.IndexOf("***REDACTED***", StringComparison.Ordinal) >= 0,
            "DiagnosticsExporter.SanitizeText redacts env secrets, Bearer/sk tokens, and OneNote page XML");

        AppSettings diagSettings = new AppSettings();
        diagSettings.LlmApiKey = "sk-secret-unit-test-123456";
        diagSettings.AdminPassword = "SuperSecretPwd!99";
        diagSettings.JwtSecret = "JwtSecretUnitTestValue999";
        diagSettings.SystemAesKey = "AesKeyUnitTestValue1234567890ab";
        diagSettings.LlmApiBase = "https://api.deepseek.com/v1";
        diagSettings.ChatModel = "deepseek-flash";
        EngineManager diagEng = new EngineManager(diagSettings);
        string report = DiagnosticsExporter.BuildOneClickReport(diagSettings, diagEng, "1.0.0", "开源版 · MIT No Anthropic");
        Check(report.IndexOf("[Windows 系统与硬件]", StringComparison.Ordinal) >= 0 &&
              report.IndexOf("[运行时组件]", StringComparison.Ordinal) >= 0 &&
              report.IndexOf("[Office 与 OneNote 详情]", StringComparison.Ordinal) >= 0 &&
              report.IndexOf("[本地检索引擎与向量组件]", StringComparison.Ordinal) >= 0 &&
              report.IndexOf("[脱敏配置摘要]", StringComparison.Ordinal) >= 0 &&
              report.IndexOf("sk-secret-unit-test-123456", StringComparison.Ordinal) < 0 &&
              report.IndexOf("SuperSecretPwd!99", StringComparison.Ordinal) < 0 &&
              report.IndexOf("JwtSecretUnitTestValue999", StringComparison.Ordinal) < 0 &&
              report.IndexOf("AesKeyUnitTestValue1234567890ab", StringComparison.Ordinal) < 0 &&
              report.IndexOf("JiebaDictExists=", StringComparison.Ordinal) >= 0,
            "DiagnosticsExporter.BuildOneClickReport includes all required sections, JiebaDictExists, and zero sensitive secrets");

        // gojieba 词典目录解析（修复目标机退出码 2）
        string isolatedEng = Path.Combine(Path.Combine(root, "isolated_app"), "engine");
        string isolatedDict = Path.Combine(isolatedEng, "dict");
        Directory.CreateDirectory(isolatedDict);
        string[] dictFiles = new string[] { "jieba.dict.utf8", "hmm_model.utf8", "user.dict.utf8", "idf.utf8", "stop_words.utf8" };
        for (int df = 0; df < dictFiles.Length; df++)
            File.WriteAllText(Path.Combine(isolatedDict, dictFiles[df]), "stub");
        Check(EngineManager.ResolveJiebaDictDir(isolatedEng) == isolatedDict,
            "EngineManager.ResolveJiebaDictDir resolves dict dir when all 5 files exist");
        File.Delete(Path.Combine(isolatedDict, "jieba.dict.utf8"));
        Check(!EngineManager.HasAllJiebaDictFiles(isolatedDict),
            "EngineManager.HasAllJiebaDictFiles returns false when a required dict file is missing");

        // 32位/64位 Office 注册表视图匹配 + OneNote isCurrentlyViewed 活动页兜底解析
        Check(!OneNoteAddinHealth.MatchesRequiredAddinView("x86", true, false) &&
              OneNoteAddinHealth.MatchesRequiredAddinView("x86", false, true) &&
              !OneNoteAddinHealth.MatchesRequiredAddinView("x64", false, true) &&
              OneNoteAddinHealth.MatchesRequiredAddinView("x64", true, false),
            "OneNoteAddinHealth.MatchesRequiredAddinView enforces HKLM32 for x86 OneNote and HKLM64 for x64 OneNote");

        string viewedXml = "<one:Notebooks xmlns:one=\"http://schemas.microsoft.com/office/onenote/2013/onenote\">" +
            "<one:Notebook name=\"技术资料\">" +
            "<one:Section name=\"OneNote_RecycleBin\" ID=\"{REC}\" isInRecycleBin=\"true\"><one:Page ID=\"{RECP}\" name=\"回收站页面\" isCurrentlyViewed=\"true\" /></one:Section>" +
            "<one:Section name=\"Linux笔记\" ID=\"{SEC1}\"><one:Page ID=\"{PG1}\" name=\"普通页面\" /><one:Page ID=\"{PG2}\" name=\"Postfix邮件\" isCurrentlyViewed=\"true\" /></one:Section>" +
            "</one:Notebook></one:Notebooks>";
        PageMapEntry viewedEntry = OneNoteComService.FindCurrentlyViewedPage(viewedXml);
        Check(viewedEntry != null && viewedEntry.PageId == "{PG2}" && viewedEntry.Title == "Postfix邮件" &&
              viewedEntry.Section == "Linux笔记" && viewedEntry.Notebook == "技术资料",
            "OneNoteComService.FindCurrentlyViewedPage resolves active page while skipping RecycleBin");

        // 轻量在线更新包优选 + 缺失时自动回退全量包
        string dualReleaseJson = "{\"tag_name\":\"v1.0.3\",\"html_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/tag/v1.0.3\",\"body\":\"Lite update\",\"assets\":[" +
            "{\"name\":\"SHA256SUMS.txt\",\"browser_download_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.3/SHA256SUMS.txt\"}," +
            "{\"name\":\"NoteRAG-Setup-1.0.3-FreeBeta.exe\",\"browser_download_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.3/NoteRAG-Setup-1.0.3-FreeBeta.exe\"}," +
            "{\"name\":\"NoteRAG-Update-1.0.3-FreeBeta.exe\",\"browser_download_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.3/NoteRAG-Update-1.0.3-FreeBeta.exe\"}]}";
        GitHubReleaseInfo litePref = UpdateService.ParseLatestReleaseJson("kalen2482/NoteRAG-Releases", "1.0.2", dualReleaseJson, true);
        GitHubReleaseInfo fullPref = UpdateService.ParseLatestReleaseJson("kalen2482/NoteRAG-Releases", "1.0.2", dualReleaseJson, false);
        Check(litePref.IsLitePackage && litePref.AssetName == "NoteRAG-Update-1.0.3-FreeBeta.exe" &&
              !fullPref.IsLitePackage && fullPref.AssetName == "NoteRAG-Setup-1.0.3-FreeBeta.exe",
            "UpdateService.ParseLatestReleaseJson selects lightweight Update package when preferred and Setup package otherwise");

        // 双向联动开关（打开 OneNote 自动启动 NoteRAG / 关闭 NoteRAG 同时关闭 OneNote）持久化
        string lcDir = Path.Combine(root, "lifecycle_cfg");
        SettingsStore lcStore = new SettingsStore(lcDir);
        string lcP1, lcP2, lcK, lcErr;
        bool lcU;
        Dictionary<string, object> lcPayload = new Dictionary<string, object>
        {
            { "autoStartWithOneNote", false },
            { "followOneNoteLifecycle", false },
            { "closeOneNoteOnExit", true }
        };
        AppSettings lcSet = new AppSettings();
        bool lcOk = SettingsStore.TryApplyAndSaveWebSettings(
            lcPayload, lcSet, lcStore, LocalEmbeddingSetup.DefaultBundledModelName, LocalEmbeddingSetup.QwenModelName,
            null, out lcP1, out lcP2, out lcU, out lcK, out lcErr);
        AppSettings lcReloaded = new SettingsStore(lcDir).Load();
        Check(lcOk && !lcReloaded.AutoStartWithOneNote && !lcReloaded.FollowOneNoteLifecycle && lcReloaded.CloseOneNoteOnExit,
            "SettingsStore persists AutoStartWithOneNote and CloseOneNoteOnExit independently");

        // MarkDesk 全套扩展/CommonMark/GFM 行内与块级排版渲染验证
        string inlineSample = "这是***粗斜体***、<u>下划线</u>、H<sub>2</sub>O、<kbd>Ctrl</kbd>+$E = mc^2$、带脚注[^note]、https://github.com/kalen2482/MarkDesk、![示例图](https://placehold.co/960x260/EEF4FF/2563EB?text=MarkDesk) 与 \\*星号\\* \\#井号 \\[方括号\\]";
        string inlineHtml = OneNoteSelectionEditor.FormatInlineRichHtml(inlineSample);
        Check(inlineHtml.IndexOf("font-weight:bold;font-style:italic", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("text-decoration:underline", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("<sub>2</sub>", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("&nbsp;Ctrl&nbsp;", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("Cambria Math", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("[note]", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("<a href=\"https://github.com/kalen2482/MarkDesk\">", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("![", StringComparison.Ordinal) < 0 &&
              inlineHtml.IndexOf("*星号*", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("\\*", StringComparison.Ordinal) < 0 &&
              inlineHtml.IndexOf("#井号", StringComparison.Ordinal) >= 0 &&
              inlineHtml.IndexOf("[方括号]", StringComparison.Ordinal) >= 0,
            "OneNoteSelectionEditor.FormatInlineRichHtml renders bold-italic, u/sub/kbd, inline math, footnotes, bare URLs, images, and backslash escapes");

        string markDeskBlock =
            "# 标题一\n\n" +
            "[TOC]\n\n" +
            "| 语法 | 标准/扩展 | 状态 |\n" +
            "| :--- | :---: | ---: |\n" +
            "| 表格 | GFM | 支持 |\n\n" +
            "$$\n\\sum_{i=1}^{n} i = \\frac{n(n+1)}{2}\n$$\n\n" +
            "> [!TIP]\n> 提示块第一行\n> 提示块第二行\n\n" +
            "[^note]: 脚注内容。\n\n" +
            "```mermaid\nflowchart LR\n  A[编写 Markdown] --> B[实时预览]\n  B --> C[专注创作]\n```\n\n" +
            "<details>\n<summary>点击展开</summary>\n\n内部说明文本。\n</details>\n";
        bool mdTodo;
        int mdHead;
        List<string> blockOes = LiveMarkdownEngine.ConvertBlockMarkdownToOeXmls(markDeskBlock, out mdTodo, out mdHead);
        string joinedOes = string.Join("\n", blockOes.ToArray());
        int greenCallouts = 0;
        int posGreen = 0;
        while ((posGreen = joinedOes.IndexOf("shadingColor=\"#EDF6F0\"", posGreen, StringComparison.Ordinal)) >= 0) { greenCallouts++; posGreen++; }
        int pngCount = 0;
        int posPng = 0;
        while ((posPng = joinedOes.IndexOf("<one:Image format=\"png\"><one:Data>", posPng, StringComparison.Ordinal)) >= 0) { pngCount++; posPng++; }
        int bodyPos = joinedOes.IndexOf("内部说明文本。", StringComparison.Ordinal);
        int fnPos = joinedOes.IndexOf("[note]", StringComparison.Ordinal);
        Check(joinedOes.IndexOf("📑 页面目录", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("alignment=\"center\"", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("alignment=\"right\"", StringComparison.Ordinal) >= 0 &&
              pngCount >= 2 &&
              greenCallouts == 1 &&
              OneNoteSelectionEditor.BuildCalloutOe(CalloutKind.Success, "x").IndexOf("Column index=\"1\"", StringComparison.Ordinal) < 0 &&
              joinedOes.IndexOf("\u258E", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf(">提示<", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("提示块第一行", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("提示块第二行", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("collapsed=\"true\"", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("<one:OEChildren>", StringComparison.Ordinal) >= 0 &&
              joinedOes.IndexOf("\u25B8 点击展开", StringComparison.Ordinal) >= 0 &&
              bodyPos >= 0 && fnPos > bodyPos &&
              joinedOes.IndexOf("<details>", StringComparison.Ordinal) < 0,
            "LiveMarkdownEngine.ConvertBlockMarkdownToOeXmls aligns TOC, GFM table alignment, math/Mermaid PNGs, 1-col slim Callout, native collapsible details with triangle, and bottom footnotes");

        string doneTodoOe = OneNoteSelectionEditor.BuildTodoOe("已完成任务", true);
        string openTodoOe = OneNoteSelectionEditor.BuildTodoOe("待完成任务", false);
        Check(doneTodoOe.IndexOf("completed=\"true\"", StringComparison.Ordinal) >= 0 &&
              doneTodoOe.IndexOf("completionDate=\"", StringComparison.Ordinal) >= 0 &&
              openTodoOe.IndexOf("completed=\"false\"", StringComparison.Ordinal) >= 0 &&
              openTodoOe.IndexOf("completionDate=", StringComparison.Ordinal) < 0,
            "BuildTodoOe emits completionDate ISO timestamp only for checked tasks");

        Check(OneNoteSelectionEditor.NormalizeRemoteImageUrl("https://placehold.co/960x260/EEF4FF/2563EB?text=MarkDesk") ==
              "https://placehold.co/960x260/EEF4FF/2563EB.png?text=MarkDesk" &&
              OneNoteSelectionEditor.NormalizeRemoteImageUrl("https://example.com/a.jpg?v=1") ==
              "https://example.com/a.jpg?v=1",
            "NormalizeRemoteImageUrl converts extensionless placehold.co URLs to PNG cleanly");

        string tmpImgPath = Path.Combine(root, "sample_wide.png");
        using (System.Drawing.Bitmap rawBmp = new System.Drawing.Bitmap(960, 260))
        using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(rawBmp))
        {
            g.Clear(System.Drawing.Color.AliceBlue);
            rawBmp.Save(tmpImgPath, System.Drawing.Imaging.ImageFormat.Png);
        }
        string directImgOe = OneNoteSelectionEditor.TryBuildImageOeFromSource(tmpImgPath, "示例");
        bool imgTodo; int imgHead;
        List<string> imgMdOes = LiveMarkdownEngine.ConvertBlockMarkdownToOeXmls("- ![示例](" + tmpImgPath + ")", out imgTodo, out imgHead);
        Check(!string.IsNullOrEmpty(directImgOe) &&
              directImgOe.IndexOf("<one:Image format=\"png\"><one:Data>", StringComparison.Ordinal) >= 0 &&
              imgMdOes.Count == 1 &&
              imgMdOes[0].IndexOf("<one:Image format=\"png\"><one:Data>", StringComparison.Ordinal) >= 0,
            "LiveMarkdownEngine embeds standalone and bulleted Markdown images cleanly as PNG");

        int mw, mh;
        byte[] sumPng = LatexMathRenderer.TryRenderPng(@"\sum_{i=1}^{n} i = \frac{n(n+1)}{2}", out mw, out mh);
        int sw, sh;
        byte[] sqrtPng = LatexMathRenderer.TryRenderPng(@"\sqrt{a^2 + b^2}", out sw, out sh);
        bool sumHasInk = false;
        if (sumPng != null)
        {
            using (MemoryStream ms = new MemoryStream(sumPng))
            using (System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(ms))
            {
                for (int y = 0; y < bmp.Height && !sumHasInk; y += 3)
                    for (int x = 0; x < bmp.Width; x += 3)
                        if (bmp.GetPixel(x, y).R < 220) { sumHasInk = true; break; }
            }
        }
        Check(sumPng != null && sumPng.Length > 100 && sumPng[0] == 0x89 && sumPng[1] == 0x50 && sumPng[2] == 0x4E && sumPng[3] == 0x47 &&
              mw > 100 && mh > 40 && sumHasInk && sqrtPng != null && sw > 60 && sh > 30,
            "LatexMathRenderer renders stacked summation/fraction and radical PNGs cleanly offline");

        int flw, flh, tdw, tdh, sqw, sqh;
        byte[] lrPng = MermaidDiagramRenderer.TryRenderPng("flowchart LR\n  A[编写 Markdown] --> B[实时预览]\n  B --> C[专注创作]", out flw, out flh);
        byte[] tdPng = MermaidDiagramRenderer.TryRenderPng("flowchart TD\n  Start([开始]) --> Check{条件?}\n  Check -->|是| Done[完成]", out tdw, out tdh);
        byte[] seqPng = MermaidDiagramRenderer.TryRenderPng("sequenceDiagram\n  A->>B: 请求\n  B-->>A: 响应", out sqw, out sqh);
        bool gTodo; int gHead;
        List<string> ganttFallback = LiveMarkdownEngine.ConvertBlockMarkdownToOeXmls("```mermaid\ngantt\n  title 计划\n```", out gTodo, out gHead);
        string ganttJoined = string.Join("\n", ganttFallback.ToArray());
        Check(lrPng != null && lrPng[0] == 0x89 && lrPng[1] == 0x50 && flw > flh && flw >= 280 &&
              tdPng != null && tdPng[0] == 0x89 && tdw >= 120 && tdh >= 120 &&
              seqPng != null && seqPng[0] == 0x89 && sqw >= 180 && sqh >= 120 &&
              ganttJoined.IndexOf("MERMAID", StringComparison.Ordinal) >= 0,
            "MermaidDiagramRenderer renders flowchart LR/TD and sequence diagrams cleanly and falls back on unsupported gantt");

        bool openTodo; int openHead;
        List<string> openDetailsOes = LiveMarkdownEngine.ConvertBlockMarkdownToOeXmls("<details open>\n<summary>已展开</summary>\n\n正文内容。\n</details>", out openTodo, out openHead);
        string openJoined = string.Join("\n", openDetailsOes.ToArray());
        Check(openJoined.IndexOf("<one:OEChildren>", StringComparison.Ordinal) >= 0 &&
              openJoined.IndexOf("collapsed=\"true\"", StringComparison.Ordinal) < 0 &&
              openJoined.IndexOf("已展开", StringComparison.Ordinal) >= 0 &&
              openJoined.IndexOf("正文内容。", StringComparison.Ordinal) >= 0,
            "LiveMarkdownEngine emits non-collapsed OneNote OEChildren for <details open>");

        string bgeArgs = LocalEmbeddingSetup.BuildServerArguments(@"C:\models\bge.gguf", false, "bge-base-zh-v1.5", 12180, 8);
        string qwenArgs = LocalEmbeddingSetup.BuildServerArguments(@"C:\models\qwen.gguf", true, "Qwen3-Embedding-0.6B", 12180, 8);
        Check(bgeArgs.IndexOf("--parallel 4", StringComparison.Ordinal) >= 0 &&
              bgeArgs.IndexOf("--ctx-size 2048", StringComparison.Ordinal) >= 0 &&
              bgeArgs.IndexOf("--batch-size 2048", StringComparison.Ordinal) >= 0 &&
              bgeArgs.IndexOf("--ubatch-size 2048", StringComparison.Ordinal) >= 0 &&
              bgeArgs.IndexOf("--cont-batching", StringComparison.Ordinal) >= 0 &&
              bgeArgs.IndexOf("--threads 8 --threads-batch 8", StringComparison.Ordinal) >= 0 &&
              qwenArgs.IndexOf("--parallel 2", StringComparison.Ordinal) >= 0 &&
              qwenArgs.IndexOf("--ctx-size 4096", StringComparison.Ordinal) >= 0,
            "LocalEmbeddingSetup.BuildServerArguments enables multi-slot continuous batching");

        AppSettings remoteSet = new AppSettings { UseLocalEmbedding = false };
        AppSettings qwenSet = new AppSettings { UseLocalEmbedding = true, EmbeddingModel = LocalEmbeddingSetup.QwenModelName };
        AppSettings bgeSet = new AppSettings { UseLocalEmbedding = true, EmbeddingModel = LocalEmbeddingSetup.DefaultBundledModelName };
        string etaText = IngestService.FormatThroughputEta(20, 200, 5.0);
        Check(IngestService.ResolveConcurrency(remoteSet) == 6 &&
              IngestService.ResolveConcurrency(qwenSet) == 2 &&
              IngestService.ResolveConcurrency(bgeSet) >= 2 &&
              IngestService.NextPollDelayMs(150) == 250 &&
              IngestService.NextPollDelayMs(250) == 400 &&
              IngestService.NextPollDelayMs(400) == 700 &&
              IngestService.NextPollDelayMs(700) == 1000 &&
              IngestService.NextPollDelayMs(1000) == 1000 &&
              etaText.IndexOf("4.0 篇/秒", StringComparison.Ordinal) >= 0,
            "IngestService resolves concurrency, adaptive backoff, and throughput ETA formatting");

        // 多文档滑动窗口并发流水线测试（5 篇均需 1 次 pending 再 completed，应远快于旧版 2s×5 串行等待）
        string pipeDir = Path.Combine(root, "pipeline-5");
        Directory.CreateDirectory(pipeDir);
        for (int idx = 1; idx <= 5; idx++)
            File.WriteAllText(Path.Combine(pipeDir, "note-" + idx + ".md"), "# Note " + idx + "\nBody " + idx, Encoding.UTF8);

        int pipePort;
        TcpListener pipeListener = StartServer(out pipePort);
        int uploadSeq = 0;
        Dictionary<string, int> statusPolls = new Dictionary<string, int>(StringComparer.Ordinal);
        Thread pipeServer = new Thread(new ThreadStart(delegate
        {
            while (true)
            {
                try
                {
                    using (TcpClient peer = pipeListener.AcceptTcpClient())
                    using (NetworkStream stream = peer.GetStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                    {
                        string reqLine = reader.ReadLine();
                        if (string.IsNullOrEmpty(reqLine)) continue;
                        int contentLen = 0;
                        string header;
                        while (!string.IsNullOrEmpty(header = reader.ReadLine()))
                        {
                            if (header.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                                int.TryParse(header.Substring("Content-Length:".Length).Trim(), out contentLen);
                        }
                        if (contentLen > 0)
                        {
                            char[] discard = new char[contentLen];
                            int totalRead = 0;
                            while (totalRead < contentLen)
                            {
                                int n = reader.Read(discard, totalRead, contentLen - totalRead);
                                if (n <= 0) break;
                                totalRead += n;
                            }
                        }

                        string jsonBody = "{\"success\":true,\"data\":[]}";
                        if (reqLine.StartsWith("GET /api/v1/knowledge-bases/kb-pipe/knowledge?", StringComparison.Ordinal))
                        {
                            jsonBody = "{\"success\":true,\"data\":[]}";
                        }
                        else if (reqLine.StartsWith("POST /api/v1/knowledge-bases/kb-pipe/knowledge/file ", StringComparison.Ordinal))
                        {
                            uploadSeq++;
                            string newId = "doc-" + uploadSeq;
                            jsonBody = "{\"success\":true,\"data\":{\"id\":\"" + newId + "\",\"parse_status\":\"pending\"}}";
                        }
                        else if (reqLine.StartsWith("GET /api/v1/knowledge/", StringComparison.Ordinal))
                        {
                            string pathPart = reqLine.Split(' ')[1];
                            string docId = pathPart.Substring("/api/v1/knowledge/".Length);
                            int q = docId.IndexOf('?');
                            if (q >= 0) docId = docId.Substring(0, q);
                            int c = statusPolls.ContainsKey(docId) ? statusPolls[docId] + 1 : 1;
                            statusPolls[docId] = c;
                            string ps = c >= 2 ? "completed" : "pending";
                            jsonBody = "{\"success\":true,\"data\":{\"id\":\"" + docId + "\",\"parse_status\":\"" + ps + "\"}}";
                        }

                        byte[] bodyBytes = Encoding.UTF8.GetBytes(jsonBody);
                        byte[] headBytes = Encoding.ASCII.GetBytes(
                            "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: " +
                            bodyBytes.Length + "\r\nConnection: close\r\n\r\n");
                        stream.Write(headBytes, 0, headBytes.Length);
                        stream.Write(bodyBytes, 0, bodyBytes.Length);
                        stream.Flush();
                    }
                }
                catch { break; }
            }
        }));
        pipeServer.IsBackground = true;
        pipeServer.Start();

        IngestResult pipeRes;
        System.Diagnostics.Stopwatch pipeWatch = System.Diagnostics.Stopwatch.StartNew();
        try
        {
            AppSettings pipeSet = new AppSettings();
            pipeSet.EngineBaseUrl = "http://127.0.0.1:" + pipePort;
            pipeSet.UseLocalEmbedding = true;
            pipeSet.EmbeddingModel = LocalEmbeddingSetup.DefaultBundledModelName;
            WeknoraClient pipeClient = new WeknoraClient(pipeSet);
            IngestService pipeIngest = new IngestService(pipeSet, pipeClient);
            pipeRes = pipeIngest.IngestDirectory(pipeDir, "kb-pipe", null, CancellationToken.None);
        }
        finally { pipeListener.Stop(); }
        pipeWatch.Stop();
        Check(pipeRes.Added == 5 && pipeRes.Ok == 5 && pipeRes.Failures.Count == 0 &&
              pipeWatch.ElapsedMilliseconds < 3500,
            "IngestService sliding-window pipeline ingests 5 documents cleanly without serial 2s stall");

        // 限定笔记本检索隔离测试：选定「技术与学习资料」时绝不泄露「客户案例库」笔记本条目
        string scopeDir = Path.Combine(root, "scope-notes");
        Directory.CreateDirectory(Path.Combine(scopeDir, "技术与学习资料"));
        Directory.CreateDirectory(Path.Combine(scopeDir, "客户案例库"));
        File.WriteAllText(Path.Combine(scopeDir, "技术与学习资料", "linux.md"), "# Linux 排查\nPostfix 邮件配置说明", Encoding.UTF8);
        File.WriteAllText(Path.Combine(scopeDir, "客户案例库", "示例租赁客户A.md"), "# 示例租赁客户A\n示例设备业务 40-50人", Encoding.UTF8);
        SourceResolver scopeResolver = new SourceResolver(scopeDir);
        List<ChatReference> mixedRefs = new List<ChatReference>
        {
            new ChatReference { Title = "示例租赁客户A", FileName = "客户案例库/示例租赁客户A.md", Content = "示例设备业务 40-50人" },
            new ChatReference { Title = "linux", FileName = "技术与学习资料/linux.md", Content = "Postfix 邮件配置说明" }
        };
        List<ChatReference> onlyOtherRefs = new List<ChatReference>
        {
            new ChatReference { Title = "示例租赁客户A", FileName = "客户案例库/示例租赁客户A.md", Content = "示例设备业务 40-50人" }
        };
        List<ChatReference> strictHit = ChatGrounding.FilterByNotebookScope(mixedRefs, "技术与学习资料", scopeResolver, scopeDir);
        List<ChatReference> strictEmpty = ChatGrounding.FilterByNotebookScope(onlyOtherRefs, "技术与学习资料", scopeResolver, scopeDir);
        string scopedQ = ChatGrounding.BuildScopedQuery("技术与学习资料", "哪篇提到了示例租赁客户", strictHit);
        Check(strictHit.Count == 1 &&
              strictHit[0].Title == "linux" &&
              strictEmpty.Count == 0 &&
              scopedQ.IndexOf("「技术与学习资料」", StringComparison.Ordinal) >= 0 &&
              scopedQ.IndexOf("示例租赁客户", StringComparison.Ordinal) >= 0 &&
              scopedQ.IndexOf("示例设备业务 40-50人", StringComparison.Ordinal) < 0,
            "ChatGrounding strictly isolates notebook-scoped references and prompts without cross-notebook leakage");

        // ChatStream 首轮零字节意外断开（IOException）自动重试一次并成功恢复测试
        int retryPort;
        TcpListener retryListener = StartServer(out retryPort);
        int retryConnCount = 0;
        Thread retryServer = new Thread(new ThreadStart(delegate
        {
            while (true)
            {
                try
                {
                    using (TcpClient peer = retryListener.AcceptTcpClient())
                    using (NetworkStream stream = peer.GetStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                    {
                        string reqLine = reader.ReadLine();
                        if (string.IsNullOrEmpty(reqLine)) continue;
                        int cl = 0;
                        string h;
                        while (!string.IsNullOrEmpty(h = reader.ReadLine()))
                        {
                            if (h.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                                int.TryParse(h.Substring("Content-Length:".Length).Trim(), out cl);
                        }
                        if (cl > 0)
                        {
                            char[] buf = new char[cl];
                            int got = 0;
                            while (got < cl) { int n = reader.Read(buf, got, cl - got); if (n <= 0) break; got += n; }
                        }

                        int curConn = Interlocked.Increment(ref retryConnCount);
                        if (curConn == 1)
                        {
                            byte[] hdr = Encoding.ASCII.GetBytes(
                                "HTTP/1.1 200 OK\r\nContent-Type: text/event-stream\r\nTransfer-Encoding: chunked\r\n\r\n");
                            stream.Write(hdr, 0, hdr.Length);
                            stream.Flush();
                            // 发送 RST 模拟本地引擎或网关在零正文字节前突然断开，触发 SseChatClient IOException
                            peer.Client.LingerState = new System.Net.Sockets.LingerOption(true, 0);
                            continue;
                        }

                        string sseBody = "data: {\"response_type\":\"answer\",\"content\":\"重试后正常返回\"}\n\n";
                        byte[] sseBytes = Encoding.UTF8.GetBytes(sseBody);
                        byte[] okHdr = Encoding.ASCII.GetBytes(
                            "HTTP/1.1 200 OK\r\nContent-Type: text/event-stream; charset=utf-8\r\nContent-Length: " +
                            sseBytes.Length + "\r\nConnection: close\r\n\r\n");
                        stream.Write(okHdr, 0, okHdr.Length);
                        stream.Write(sseBytes, 0, sseBytes.Length);
                        stream.Flush();
                    }
                }
                catch { break; }
            }
        }));
        retryServer.IsBackground = true;
        retryServer.Start();

        ChatAnswer retryAns;
        try
        {
            AppSettings retrySet = new AppSettings();
            retrySet.EngineBaseUrl = "http://127.0.0.1:" + retryPort;
            WeknoraClient retryClient = new WeknoraClient(retrySet);
            retryAns = retryClient.ChatStream("sess-retry", "测试零字节自动重试", "kb-retry", null, CancellationToken.None);
        }
        finally { retryListener.Stop(); }
        Check(!retryAns.Aborted && !retryAns.HasError && retryAns.Text == "重试后正常返回" &&
              Interlocked.CompareExchange(ref retryConnCount, 0, 0) == 2,
            "WeknoraClient.ChatStream automatically retries once after a zero-byte stream abort");

        string paddedDesc = new string('a', 600);
        string longReleaseBody =
            "## NoteRAG v1.0.5 (Free Beta)\n\n" +
            "### 下载说明：首次安装 vs 旧版升级（选哪个包？）\n\n" +
            "| 使用场景 | 下载文件 | 大小 | 说明 |\n" +
            "| :--- | :--- | :--- | :--- |\n" +
            "| **首次安装 / 干净重装（必选）** | `NoteRAG-Setup-1.0.5-FreeBeta.exe` | 约 178.9 MB | " + paddedDesc + " |\n\n" +
            "### 更新亮点\n\n" +
            "- **Markdown 排版增强**：支持 Slim 提示块与离线公式渲染\n" +
            "- **向量化提速 5–10 倍**：多槽位连续批处理\n";
        string longRelJson = "{\"tag_name\":\"v1.0.5\",\"html_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/tag/v1.0.5\",\"body\":" +
            new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(longReleaseBody) +
            ",\"assets\":[{\"name\":\"NoteRAG-Setup-1.0.5-FreeBeta.exe\",\"browser_download_url\":\"https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.5/NoteRAG-Setup-1.0.5-FreeBeta.exe\"}]}";
        GitHubReleaseInfo longRel = UpdateService.ParseLatestReleaseJson("kalen2482/NoteRAG-Releases", "1.0.4", longRelJson);
        string cleanChangelog = UpdateService.ExtractChangelogMarkdown(longRel.Notes);
        Check(longRel.Notes.Length > 850 &&
              longRel.Notes.IndexOf("### 更新亮点", StringComparison.Ordinal) >= 0 &&
              cleanChangelog.IndexOf("下载说明", StringComparison.Ordinal) < 0 &&
              cleanChangelog.IndexOf("| :--- |", StringComparison.Ordinal) < 0 &&
              cleanChangelog.IndexOf("NoteRAG v1.0.5", StringComparison.Ordinal) < 0 &&
              cleanChangelog.IndexOf("### 更新亮点", StringComparison.Ordinal) >= 0 &&
              cleanChangelog.IndexOf("\n- **Markdown 排版增强**", StringComparison.Ordinal) >= 0 &&
              cleanChangelog.IndexOf("\n- **向量化提速 5–10 倍**", StringComparison.Ordinal) >= 0 &&
              UpdateService.ExtractChangelogMarkdown("Bug fixes") == "Bug fixes",
            "UpdateService preserves >800-char release notes and ExtractChangelogMarkdown strips download table while keeping formatted bullets");

        // 1. OneNote 最大化/重叠自动分屏空间计算（左右停靠 + 极小屏防护）
        System.Drawing.Rectangle wa1080 = new System.Drawing.Rectangle(0, 0, 1920, 1040);
        bool adjMaxRight, adjMaxLeft, adjRoomy, adjOverlapRight, adjTiny;
        System.Drawing.Rectangle resMaxRight = OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds(
            wa1080, wa1080, true, 420, DockSide.Right, out adjMaxRight);
        System.Drawing.Rectangle resMaxLeft = OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds(
            wa1080, wa1080, true, 420, DockSide.Left, out adjMaxLeft);
        System.Drawing.Rectangle resRoomy = OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds(
            wa1080, new System.Drawing.Rectangle(0, 0, 1400, 1000), false, 420, DockSide.Right, out adjRoomy);
        System.Drawing.Rectangle resOverlap = OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds(
            wa1080, new System.Drawing.Rectangle(100, 50, 1800, 960), false, 420, DockSide.Right, out adjOverlapRight);
        System.Drawing.Rectangle resTiny = OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds(
            new System.Drawing.Rectangle(0, 0, 800, 600), new System.Drawing.Rectangle(0, 0, 800, 600), true, 420, DockSide.Right, out adjTiny);
        Check(adjMaxRight && resMaxRight == new System.Drawing.Rectangle(0, 0, 1500, 1040) &&
              adjMaxLeft && resMaxLeft == new System.Drawing.Rectangle(420, 0, 1500, 1040) &&
              !adjRoomy &&
              adjOverlapRight && resOverlap.Left == 100 && resOverlap.Right == 1500 &&
              !adjTiny,
            "OneNoteDockTracker.ComputeReservedOneNoteVisibleBounds calculates right/left split bounds cleanly and guards small screens");

        // 2. F11 无边框全屏识别（覆盖任务栏为真全屏，普通最大化与自动隐藏任务栏不误判）
        System.Drawing.Rectangle mon1080 = new System.Drawing.Rectangle(0, 0, 1920, 1080);
        Check(OneNoteDockTracker.IsTrueFullscreen(mon1080, mon1080, wa1080) &&
              !OneNoteDockTracker.IsTrueFullscreen(new System.Drawing.Rectangle(-8, -8, 1936, 1056), mon1080, wa1080) &&
              !OneNoteDockTracker.IsTrueFullscreen(mon1080, mon1080, mon1080),
            "OneNoteDockTracker.IsTrueFullscreen detects taskbar-covering F11 fullscreen without misclassifying normal maximize");

        // 3. ReserveSpaceWhenOneNoteMaximized 默认迁移兼容与显式关闭持久化
        string resCfgDir = Path.Combine(root, "reserve_space_cfg");
        Directory.CreateDirectory(resCfgDir);
        File.WriteAllText(Path.Combine(resCfgDir, "settings.json"), "{\"DockToOneNote\":true,\"UiModeInitialized\":true}", Encoding.UTF8);
        SettingsStore resStore = new SettingsStore(resCfgDir);
        AppSettings resLegacy = resStore.Load();
        bool legacyDefaultedOn = resLegacy.ReserveSpaceWhenOneNoteMaximized && resLegacy.ReserveSpaceInitialized;
        string rP1, rP2, rK, rErr;
        bool rU;
        Dictionary<string, object> resOffPayload = new Dictionary<string, object>
        {
            { "dockToOneNote", true },
            { "reserveSpaceWhenOneNoteMaximized", false }
        };
        bool resSavedOk = SettingsStore.TryApplyAndSaveWebSettings(
            resOffPayload, resLegacy, resStore, LocalEmbeddingSetup.DefaultBundledModelName, LocalEmbeddingSetup.QwenModelName,
            null, out rP1, out rP2, out rU, out rK, out rErr);
        AppSettings resReloaded = new SettingsStore(resCfgDir).Load();
        Check(legacyDefaultedOn &&
              resSavedOk && !resReloaded.ReserveSpaceWhenOneNoteMaximized && resReloaded.ReserveSpaceInitialized,
            "SettingsStore defaults ReserveSpaceWhenOneNoteMaximized to true for legacy configs and persists explicit opt-out");

        // 4. ExtractChangelogMarkdown 空结果不回退原文、且过滤 H5/H6 下载说明 (P2-01, P2-02)
        string dlOnlyBody = "##### 下载说明\n\n| 包名 | 大小 |\n| :--- | :--- |\n| a.exe | 10MB |\n";
        string dlWithBody = "##### 下载说明\n\n| 包名 | 大小 |\n| :--- | :--- |\n| a.exe | 10MB |\n\n### 修复列表\n- 修复问题 A\n";
        Check(UpdateService.ExtractChangelogMarkdown(dlOnlyBody) == "" &&
              UpdateService.ExtractChangelogMarkdown(dlWithBody).IndexOf("下载说明", StringComparison.Ordinal) < 0 &&
              UpdateService.ExtractChangelogMarkdown(dlWithBody).IndexOf("- 修复问题 A", StringComparison.Ordinal) >= 0,
            "UpdateService.ExtractChangelogMarkdown returns empty when stripped to nothing and strips H5/H6 download sections");

        // 5. DownloadInstaller 缺少 sha256AssetUrl 时强制失败拒绝无校验安装 (P2-03)
        bool rejectedMissingSums = false;
        try
        {
            UpdateService.DownloadInstaller(
                "https://github.com/kalen2482/NoteRAG-Releases/releases/download/v1.0.6/NoteRAG-Update-1.0.6-FreeBeta.exe",
                "NoteRAG-Update-1.0.6-FreeBeta.exe",
                "",
                null,
                CancellationToken.None);
        }
        catch (InvalidOperationException ex)
        {
            rejectedMissingSums = ex.Message.IndexOf("SHA256SUMS", StringComparison.OrdinalIgnoreCase) >= 0;
        }
        Check(rejectedMissingSums, "UpdateService.DownloadInstaller refuses unverified installer download when SHA256SUMS url is empty");

        // 6. 自动隐藏任务栏下无边框 F11 全屏识别 + 失效 PID 布局防护 (P2-04, P2-05)
        OneNoteDockTracker.SavedOneNoteLayout staleSaved = new OneNoteDockTracker.SavedOneNoteLayout
        {
            Handle = new IntPtr(999999),
            ProcessId = 424242,
            WasMaximized = true,
            OriginalRawBounds = new System.Drawing.Rectangle(0, 0, 1200, 800),
            Adjusted = true
        };
        OneNoteDockTracker.RestoreOneNoteLayout(ref staleSaved);
        Check(OneNoteDockTracker.IsTrueFullscreen(mon1080, mon1080, mon1080, true) &&
              !OneNoteDockTracker.IsTrueFullscreen(mon1080, mon1080, mon1080, false) &&
              staleSaved == null,
            "OneNoteDockTracker detects borderless fullscreen even with auto-hide taskbar and clears stale layout safely");

        // 7. LatexMathRenderer 连续多帧渲染无异常与 GDI 句柄泄漏 (P2-06)
        bool mathStressOk = true;
        for (int mi = 0; mi < 20; mi++)
        {
            int rw, rh;
            byte[] p = LatexMathRenderer.TryRenderPng(@"\frac{a_" + mi + "}{b_" + mi + "} + \\sqrt{x}", out rw, out rh);
            if (p == null || p.Length < 100 || rw <= 10 || rh <= 10) { mathStressOk = false; break; }
        }
        Check(mathStressOk, "LatexMathRenderer renders 20 consecutive formulas cleanly after disposing owned FontFamily handles");

        // 8. IngestService 取消回滚已上传在途文档 + 跳过路径清理重复旧条目 (P2-08)
        string cancelDir = Path.Combine(root, "ingest-cancel");
        Directory.CreateDirectory(cancelDir);
        File.WriteAllText(Path.Combine(cancelDir, "doc1.md"), "# Doc 1\nBody", Encoding.UTF8);
        int cancelPort;
        TcpListener cancelListener = StartServer(out cancelPort);
        CancellationTokenSource ingestCts = new CancellationTokenSource();
        int deletedCancelIdCount = 0;
        int deletedDupIdCount = 0;
        int passPhase = 1;
        Thread cancelServer = new Thread(new ThreadStart(delegate
        {
            while (true)
            {
                try
                {
                    using (TcpClient peer = cancelListener.AcceptTcpClient())
                    using (NetworkStream stream = peer.GetStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.ASCII))
                    {
                        string reqLine = reader.ReadLine();
                        if (string.IsNullOrEmpty(reqLine)) continue;
                        int cl = 0;
                        string h;
                        while (!string.IsNullOrEmpty(h = reader.ReadLine()))
                        {
                            if (h.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                                int.TryParse(h.Substring("Content-Length:".Length).Trim(), out cl);
                        }
                        if (cl > 0)
                        {
                            char[] buf = new char[cl];
                            int got = 0;
                            while (got < cl) { int n = reader.Read(buf, got, cl - got); if (n <= 0) break; got += n; }
                        }

                        string bodyJson = "{\"success\":true}";
                        if (reqLine.StartsWith("GET /api/v1/knowledge-bases/kb-cancel/knowledge?", StringComparison.Ordinal))
                        {
                            if (passPhase == 1)
                            {
                                bodyJson = "{\"success\":true,\"data\":[]}";
                            }
                            else
                            {
                                string md5Hex = ComputeMd5HexForTest(Path.Combine(cancelDir, "doc1.md"));
                                bodyJson = "{\"success\":true,\"data\":[{\"id\":\"dup-pending\",\"file_name\":\"doc1.md\",\"file_hash\":\"" + md5Hex + "\",\"parse_status\":\"pending\"},{\"id\":\"ok-doc\",\"file_name\":\"doc1.md\",\"file_hash\":\"" + md5Hex + "\",\"parse_status\":\"completed\"}]}";
                            }
                        }
                        else if (reqLine.StartsWith("POST /api/v1/knowledge-bases/kb-cancel/knowledge/file ", StringComparison.Ordinal))
                        {
                            bodyJson = "{\"success\":true,\"data\":{\"id\":\"orphan-1\",\"parse_status\":\"pending\"}}";
                        }
                        else if (reqLine.StartsWith("GET /api/v1/knowledge/orphan-1", StringComparison.Ordinal))
                        {
                            ingestCts.Cancel();
                            bodyJson = "{\"success\":true,\"data\":{\"id\":\"orphan-1\",\"parse_status\":\"pending\"}}";
                        }
                        else if (reqLine.StartsWith("DELETE /api/v1/knowledge/orphan-1", StringComparison.Ordinal))
                        {
                            Interlocked.Increment(ref deletedCancelIdCount);
                            bodyJson = "{\"success\":true}";
                        }
                        else if (reqLine.StartsWith("DELETE /api/v1/knowledge/dup-pending", StringComparison.Ordinal))
                        {
                            Interlocked.Increment(ref deletedDupIdCount);
                            bodyJson = "{\"success\":true}";
                        }

                        byte[] b = Encoding.UTF8.GetBytes(bodyJson);
                        byte[] hdr = Encoding.ASCII.GetBytes(
                            "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: " +
                            b.Length + "\r\nConnection: close\r\n\r\n");
                        stream.Write(hdr, 0, hdr.Length);
                        stream.Write(b, 0, b.Length);
                        stream.Flush();
                    }
                }
                catch { break; }
            }
        }));
        cancelServer.IsBackground = true;
        cancelServer.Start();

        IngestResult cancelRes, dedupRes;
        try
        {
            AppSettings cSet = new AppSettings { EngineBaseUrl = "http://127.0.0.1:" + cancelPort, UseLocalEmbedding = true, EmbeddingModel = LocalEmbeddingSetup.DefaultBundledModelName };
            WeknoraClient cClient = new WeknoraClient(cSet);
            IngestService cIngest = new IngestService(cSet, cClient);
            cancelRes = cIngest.IngestDirectory(cancelDir, "kb-cancel", null, ingestCts.Token);
            passPhase = 2;
            dedupRes = cIngest.IngestDirectory(cancelDir, "kb-cancel", null, CancellationToken.None);
        }
        finally { cancelListener.Stop(); }
        Check(cancelRes.Cancelled &&
              Interlocked.CompareExchange(ref deletedCancelIdCount, 0, 0) == 1 &&
              dedupRes.Skipped == 1 &&
              Interlocked.CompareExchange(ref deletedDupIdCount, 0, 0) == 1,
            "IngestService deletes in-flight upload on cancel and deduplicates stale duplicate records on skip");

        // 9. 远端图片 URL 私网拦截 + 异常宽高比防护 (P2-09)
        int imgTW, imgTH;
        bool scaledOk = OneNoteSelectionEditor.IsSafeImageDimensions(1360, 680, 680, out imgTW, out imgTH);
        int badW, badH;
        bool extremeBlocked = OneNoteSelectionEditor.IsSafeImageDimensions(1, 200000, 680, out badW, out badH);
        Check(!OneNoteSelectionEditor.IsSafeRemoteImageUrl("http://127.0.0.1:8080/a.png") &&
              !OneNoteSelectionEditor.IsSafeRemoteImageUrl("https://localhost/a.png") &&
              !OneNoteSelectionEditor.IsSafeRemoteImageUrl("http://192.168.1.10/a.png") &&
              !OneNoteSelectionEditor.IsSafeRemoteImageUrl("http://169.254.169.254/latest/meta-data") &&
              OneNoteSelectionEditor.IsSafeRemoteImageUrl("https://placehold.co/600x200.png") &&
              scaledOk && imgTW == 680 && imgTH == 340 && !extremeBlocked,
            "OneNoteSelectionEditor blocks private/loopback image URLs and extreme image aspect ratios");

        // 10. 显式 __current_page__ 作用域下识别会话元问题 (P2-10)
        Check(ChatGrounding.ShouldRouteCurrentPageToMetaHistory("__current_page__", "", "我刚才问了什么", true) &&
              !ChatGrounding.ShouldRouteCurrentPageToMetaHistory("__current_page__", "", "我刚才问了什么", false) &&
              !ChatGrounding.ShouldRouteCurrentPageToMetaHistory("__current_page__", "", "总结这一页写了什么", true) &&
              !ChatGrounding.ShouldRouteCurrentPageToMetaHistory("__current_page__", "override", "我刚才问了什么", true),
            "ChatGrounding.ShouldRouteCurrentPageToMetaHistory routes conversation meta follow-ups out of strict page lock");
    }

    private static string ComputeMd5HexForTest(string path)
    {
        using (System.Security.Cryptography.MD5 md5 = System.Security.Cryptography.MD5.Create())
        using (FileStream fs = File.OpenRead(path))
        {
            byte[] hash = md5.ComputeHash(fs);
            StringBuilder sb = new StringBuilder(hash.Length * 2);
            for (int i = 0; i < hash.Length; i++) sb.Append(hash[i].ToString("x2"));
            return sb.ToString();
        }
    }
}
