using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;

namespace NoteRAG.App
{
    // 与内嵌 WeKnora 引擎交互的 REST 客户端
    public class WeknoraClient
    {
        private AppSettings _settings;
        private string _baseUrlFallback;
        private string _token;

        private string BaseUrl
        {
            get
            {
                if (_settings != null && !string.IsNullOrEmpty(_settings.EngineBaseUrl))
                    return _settings.EngineBaseUrl.TrimEnd('/');
                return _baseUrlFallback;
            }
        }

        public WeknoraClient(AppSettings s)
        {
            _settings = s;
            _baseUrlFallback = s.EngineBaseUrl == null ? "" : s.EngineBaseUrl.TrimEnd('/');
        }

        // 登录获取 JWT（自愈式）。
        // 流程：先登录；失败则尝试自助注册，注册成功后再登录一次拿 token。
        // 幂等保证：账号已存在时「登录成功即返回」，绝不会重复注册。
        public void Login()
        {
            if (_settings == null || string.IsNullOrWhiteSpace(_settings.AdminPassword))
            {
                throw new InvalidOperationException("本地引擎口令尚未配置（可能因配置文件损坏重置），请到「设置」页填写或重置本地引擎口令后再试。");
            }
            string authBody = BuildAuthBody();

            // 第一优先分支：正常登录。成功即返回，永不触发注册。
            try
            {
                string resp = PostJson("/api/v1/auth/login", authBody, null);
                _token = ExtractToken(resp);
                return;
            }
            catch (WebException loginWex)
            {
                HttpWebResponse loginResponse = loginWex.Response as HttpWebResponse;
                int loginStatus = loginResponse == null ? 0 : (int)loginResponse.StatusCode;
                string loginDetails = ReadResponseBody(loginResponse);

                // Registration only repairs the expected "no account / rejected credentials"
                // cases. A connection failure or server error must not trigger a registration
                // request, which can otherwise obscure the original outage or create state.
                if (loginStatus != 400 && loginStatus != 401 && loginStatus != 404)
                    throw new Exception(DescribeHttpFailure("无法登录本地引擎", loginStatus, loginDetails, loginWex), loginWex);

                // 登录失败（新机器上引擎库为空时必经此路）：尝试自助注册。
                string registerDetails;
                int registerStatus = RegisterAccount(authBody, out registerDetails);

                if (registerStatus == 201)
                {
                    // 注册成功 -> 再登录一次，拿下 access_token。
                    string resp = PostJson("/api/v1/auth/login", authBody, null);
                    _token = ExtractToken(resp);
                    return;
                }
                if (registerStatus == 400)
                {
                    // 账号已存在（多为重装/清理配置后的密码不一致）：用短超时尝试旧默认口令自愈轮换一次
                    if (!SettingsStore.IsLegacyDefaultPassword(_settings.AdminPassword))
                    {
                        try
                        {
                            string legacyBody = "{\"username\":\"" + JsonEscape(_settings.AdminUser) +
                                "\",\"email\":\"" + JsonEscape(_settings.AdminEmail) +
                                "\",\"password\":\"" + JsonEscape(SettingsStore.LegacyDefaultAdminPassword) + "\"}";
                            string legacyResp = Request("/api/v1/auth/login", "POST", legacyBody, "", 1500, CancellationToken.None);
                            string oldTok = ExtractToken(legacyResp);
                            if (!string.IsNullOrEmpty(oldTok))
                            {
                                _token = oldTok;
                                string changeErr;
                                if (ChangePassword(SettingsStore.LegacyDefaultAdminPassword, _settings.AdminPassword, out changeErr))
                                {
                                    string newResp = Request("/api/v1/auth/login", "POST", authBody, "", 5000, CancellationToken.None);
                                    _token = ExtractToken(newResp);
                                    return;
                                }
                            }
                        }
                        catch { _token = null; }
                    }

                    // 账号已存在（多为密码不符）：抛出原始登录异常，保留关键指引词。
                    string reason = ExtractErrorText(registerDetails);
                    string suffix = string.IsNullOrEmpty(reason) ? "" : " 引擎说明：" + reason;
                    throw new InvalidOperationException("本地引擎拒绝登录，且该邮箱无法重新注册（HTTP 400）。通常是因为引擎数据目录里已存在这个账号、但密码和本次请求不一致。" +
                        "这是 NoteRAG 内部使用的本机账号，界面上没有、也不需要你填写 —— 请保留引擎数据目录（里面是你的知识库），可在「设置 → 本地引擎口令」填入原口令或点击「🩺 一键诊断」联系维护人员处理。" + suffix, loginWex);
                }
                if (registerStatus == 403)
                {
                    // 引擎关闭了自助注册（invite_only）：这是内部账号问题，别把用户指向不存在的设置项。
                    throw new Exception("本地引擎已关闭自助注册，且当前账号无法登录。这是 NoteRAG 内部账号，界面上无需配置；请保留引擎数据目录并联系维护人员处理。");
                }
                // 其它非预期状态码：注册未成功，抛出原始登录异常。
                throw loginWex;
            }
        }

        /// <summary>是否已经拿到 token。</summary>
        public bool IsLoggedIn { get { return !string.IsNullOrEmpty(_token); } }

        /// <summary>
        /// 需要读引擎数据的只读界面（统计、知识库列表）用这个，而不是直接 Login()。
        /// 背景：登录原本只在"发消息 / 开始索引"时才做，于是知识库页一打开就去列文档，
        /// 请求带着空 token 被引擎拒掉（401），而 ListKnowledgeBases 内部把异常吞成空表，
        /// 界面最终显示"可检索页面 —"和一堆"未确认"——看起来像引擎连不上，实际只是没登录。
        /// </summary>
        public void EnsureLogin()
        {
            if (IsLoggedIn) return;
            Login();
        }

        // 构造登录/注册共用的请求体。引擎仅以 email + password 为准，username 会被忽略。
        private string BuildAuthBody()
        {
            return "{\"username\":\"" + JsonEscape(_settings.AdminUser) +
                   "\",\"email\":\"" + JsonEscape(_settings.AdminEmail) +
                   "\",\"password\":\"" + JsonEscape(_settings.AdminPassword) + "\"}";
        }

        /// <summary>同步修改本地引擎登录密码（升级旧版默认口令或用户在设置页改密时调用）。</summary>
        public bool ChangePassword(string oldPassword, string newPassword, out string error)
        {
            error = "";
            if (string.IsNullOrEmpty(oldPassword) || string.IsNullOrEmpty(newPassword))
            {
                error = "旧口令或新口令为空";
                return false;
            }
            try
            {
                EnsureLogin();
                string body = "{\"old_password\":\"" + JsonEscape(oldPassword) +
                              "\",\"new_password\":\"" + JsonEscape(newPassword) + "\"}";
                PostJson("/api/v1/auth/change-password", body, _token);
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        // 从登录响应中提取 token，兼容 access_token 与 token 两种字段名。
        private static string ExtractToken(string resp)
        {
            string t = ExtractJsonString(resp, "access_token");
            if (string.IsNullOrEmpty(t)) t = ExtractJsonString(resp, "token");
            return t;
        }

        // 尝试自助注册。返回 HTTP 状态码（成功 201 / 已存在或校验失败 400 / 关闭注册 403）。
        // 若请求本身失败（连不上引擎等，wex.Response 为空）则原样抛出。
        private int RegisterAccount(string body, out string responseBody)
        {
            responseBody = "";
            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(BaseUrl + "/api/v1/auth/register");
            AppSettings.ApplyLoopbackNoProxy(req);
            req.Method = "POST";
            req.ContentType = "application/json";
            req.Accept = "application/json";
            req.Timeout = 300000;
            byte[] data = Encoding.UTF8.GetBytes(body);
            req.ContentLength = data.Length;
            try
            {
                using (Stream s = req.GetRequestStream()) s.Write(data, 0, data.Length);
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                {
                    responseBody = ReadResponseBody(resp);
                    return (int)resp.StatusCode;
                }
            }
            catch (WebException wex)
            {
                HttpWebResponse r = wex.Response as HttpWebResponse;
                if (r != null)
                {
                    int code = (int)r.StatusCode;
                    responseBody = ReadResponseBody(r);
                    return code;
                }
                throw;
            }
        }

        // 列出当前空间下的知识库。引擎返回对象包数组：
        //   {"data":[{"id":"...","name":"...", ...}],"success":true}
        // 必须读 data 数组，不能把整个响应当成数组反序列化。
        public List<KbInfo> ListKnowledgeBases()
        {
            List<KbInfo> list;
            TryListKnowledgeBases(out list);
            return list;
        }

        /// <summary>
        /// 与 ListKnowledgeBases 相同，但会告诉调用方"到底是没库、还是没读到"。
        /// 两者在界面上必须区分：前者该提示"先建库/先索引"，后者该提示"引擎没就绪/没登录"。
        /// 旧实现把异常一律吞成空表，只能二选一，排障方向就被带偏。
        /// </summary>
        public bool TryListKnowledgeBases(out List<KbInfo> list)
        {
            list = new List<KbInfo>();
            try
            {
                string resp = GetJson("/api/v1/knowledge-bases", null);
                if (string.IsNullOrEmpty(resp)) return false;
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(KbInfoListWrapper));
                using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(resp)))
                {
                    KbInfoListWrapper w = (KbInfoListWrapper)ser.ReadObject(ms);
                    if (w == null) return false;
                    if (w.Data != null) list = w.Data;
                    return true;
                }
            }
            catch { return false; }
        }

        // 按名字查找知识库 id（忽略大小写）；不存在返回空串。
        // 基于 ListKnowledgeBases() 的结构化结果匹配，不再做"先找 name 再往后找 id"的脆弱字符串扫描。
        public string FindKnowledgeBase(string name)
        {
            return FindKnowledgeBase(name, null);
        }

        /// <summary>
        /// 按名字 + 嵌入模型查找知识库。
        /// embeddingModelId 非空时**只接受绑定了同一嵌入模型的库**——这一点是检索能否工作的前提：
        /// 同一个库换成另一个嵌入模型后，旧向量与新向量不在同一空间，检索会永远返回空，
        /// 而引擎不会报任何错（本次实际故障就是这样：库绑的是 bge-m3，新模型是 Qwen3，
        /// 1834 个分块一条向量都没生成）。
        /// </summary>
        public string FindKnowledgeBase(string name, string embeddingModelId)
        {
            if (string.IsNullOrEmpty(name)) return "";
            List<KbInfo> kbs = ListKnowledgeBases();
            for (int i = 0; i < kbs.Count; i++)
            {
                KbInfo kb = kbs[i];
                if (kb == null || !string.Equals(kb.Name, name, StringComparison.OrdinalIgnoreCase)) continue;
                if (string.IsNullOrEmpty(embeddingModelId)) return kb.Id == null ? "" : kb.Id;
                if (string.Equals(kb.EmbeddingModelId ?? "", embeddingModelId, StringComparison.OrdinalIgnoreCase))
                    return kb.Id == null ? "" : kb.Id;
            }
            return "";
        }

        // 创建知识库，返回新 id
        public string CreateKnowledgeBase(string name, string embeddingModel)
        {
            string body = "{\"name\":\"" + JsonEscape(name) + "\"";
            if (!string.IsNullOrEmpty(embeddingModel))
                body += ",\"embedding_model_id\":\"" + JsonEscape(embeddingModel) + "\"";
            body += "}";
            try
            {
                string resp = PostJson("/api/v1/knowledge-bases", body, null);
                return ExtractJsonString(resp, "id");
            }
            catch (WebException ex)
            {
                throw new InvalidOperationException(DescribeWebException("创建知识库失败", ex), ex);
            }
        }

        // 确保知识库存在，返回其 id
        public string EnsureKnowledgeBase(string name, string embeddingModel)
        {
            bool created;
            return EnsureKnowledgeBaseEx(name, embeddingModel, null, out created);
        }

        /// <summary>
        /// 确保存在一个**与当前嵌入模型绑定**的知识库。
        /// 同名库若绑定的是别的嵌入模型，绝不复用（复用等于把新向量写进旧向量空间，
        /// 检索永久返回空且不报错），而是新建一个独立库，名字附加模型标识以便区分。
        /// created 为 true 表示本次新建，调用方应提示用户"需要重新索引"。
        ///
        /// ★ 0.5.35：先找"名字 + 模型都对得上"的库，包括带后缀的那个。
        /// 旧实现只认**完全同名**的库，而新建时又偏偏加了后缀（"xxx · Qwen3-…"），
        /// 于是第二次调用永远找不到自己上次建的那个库，又原样再建一个 —— 同名库越积越多，
        /// 每建一个就把 78 篇笔记重新上传一遍，白烧一整轮索引。
        /// </summary>
        public string EnsureKnowledgeBaseEx(string name, string embeddingModel, string embeddingModelName, out bool created)
        {
            created = false;
            if (string.IsNullOrEmpty(embeddingModel))
                throw new InvalidOperationException("未拿到嵌入模型 ID，无法创建可检索的知识库");

            List<KbInfo> kbs;
            bool listed = TryListKnowledgeBases(out kbs);

            if (listed)
            {
                string reuse = MatchForModel(kbs, name, embeddingModel, true);
                if (!string.IsNullOrEmpty(reuse)) return reuse;
            }
            else
            {
                // 连库列表都读不到时退回老路：至少别在能读到的时候重复建库。
                string id = FindKnowledgeBase(name, embeddingModel);
                if (!string.IsNullOrEmpty(id)) return id;
            }

            string createName = name;
            // 基本名字已被别的模型的库占用：加后缀，保留旧库数据不动
            bool baseTaken = listed ? !string.IsNullOrEmpty(MatchForModel(kbs, name, null, false))
                                    : !string.IsNullOrEmpty(FindKnowledgeBase(name));
            if (baseTaken)
                createName = name + " · " + (string.IsNullOrEmpty(embeddingModelName) ? ShortModelTag(embeddingModel) : embeddingModelName);

            string createdId = CreateKnowledgeBase(createName, embeddingModel);
            created = !string.IsNullOrEmpty(createdId);
            return createdId;
        }

        /// <summary>
        /// 在库列表里挑一个"名字匹配（可选带 · 模型后缀）+ 嵌入模型匹配"的库。
        /// embeddingModel 为空表示不看模型；suffixOk 为 false 时只接受完全同名。
        /// </summary>
        private static string MatchForModel(List<KbInfo> kbs, string name, string embeddingModel, bool suffixOk)
        {
            if (kbs == null || string.IsNullOrEmpty(name)) return "";
            for (int i = 0; i < kbs.Count; i++)
            {
                KbInfo kb = kbs[i];
                if (kb == null || string.IsNullOrEmpty(kb.Id)) continue;
                string n = kb.Name ?? "";
                bool sameName = string.Equals(n, name, StringComparison.OrdinalIgnoreCase) ||
                                (suffixOk && n.StartsWith(name + " · ", StringComparison.OrdinalIgnoreCase));
                if (!sameName) continue;
                if (string.IsNullOrEmpty(embeddingModel) ||
                    string.Equals(kb.EmbeddingModelId ?? "", embeddingModel, StringComparison.OrdinalIgnoreCase))
                    return kb.Id;
            }
            return "";
        }

        // 模型 ID 不是 GUID 时直接用；是 GUID 时取末 6 位，仅用于区分库名。
        private static string ShortModelTag(string modelId)
        {
            if (string.IsNullOrEmpty(modelId)) return "model";
            return modelId.Length <= 8 ? modelId : modelId.Substring(modelId.Length - 6);
        }

        // 创建会话，返回 session id
        public string CreateSession(string title)
        {
            string body = "{\"title\":\"" + JsonEscape(title) + "\"}";
            try
            {
                string resp = PostJson("/api/v1/sessions", body, null);
                return ExtractJsonString(resp, "id");
            }
            catch (WebException ex)
            {
                throw new InvalidOperationException(DescribeWebException("创建对话会话失败", ex), ex);
            }
        }

        // 对话（旧接口，保留兼容）：阻塞读完整轮，返回原始响应
        public string Chat(string sessionId, string query, string kbId)
        {
            string body = BuildChatRequestBody(query, kbId);
            return PostJson("/api/v1/knowledge-chat/" + sessionId, body, null);
        }

        /// <summary>
        /// Search the exact KB before asking the chat model. Supplying the returned note text
        /// to the model prevents a generic chat response from claiming it cannot inspect notes.
        /// </summary>
        public List<ChatReference> SearchKnowledge(string query, string kbId)
        {
            string body = "{\"query\":\"" + JsonEscape(query) + "\",\"knowledge_base_ids\":[\"" + JsonEscape(kbId) + "\"]}";
            string response;
            try { response = Request("/api/v1/knowledge-search", "POST", body, null, 20000, CancellationToken.None); }
            catch (WebException ex)
            {
                throw new InvalidOperationException(DescribeWebException("检索笔记正文失败", ex), ex);
            }

            if (string.IsNullOrWhiteSpace(response))
                throw new InvalidDataException("笔记正文检索返回空结果");
            return ParseKnowledgeSearchResponse(response);
        }

        internal static List<ChatReference> ParseKnowledgeSearchResponse(string response)
        {
            if (string.IsNullOrWhiteSpace(response)) return new List<ChatReference>();
            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(KnowledgeSearchResponse));
            using (MemoryStream stream = new MemoryStream(Encoding.UTF8.GetBytes(response)))
            {
                KnowledgeSearchResponse result = (KnowledgeSearchResponse)serializer.ReadObject(stream);
                return result == null || result.Data == null ? new List<ChatReference>() : result.Data;
            }
        }

        /// <summary>
        /// 流式对话：逐帧回调 + 可取消；返回聚合后的答案与来源。
        /// 引擎返回 SSE（text/event-stream），references 帧在答案之前发出，含 knowledge_references[]。
        /// </summary>
        public ChatAnswer ChatStream(string sessionId, string query, string kbId, ChatFrameHandler onFrame, CancellationToken cancel)
        {
            ChatAnswer ans = new ChatAnswer();
            StringBuilder sb = new StringBuilder();
            string body = BuildChatRequestBody(query, kbId);
            byte[] data = Encoding.UTF8.GetBytes(body);

            for (int attempt = 0; attempt < 2; attempt++)
            {
                ans = new ChatAnswer();
                sb.Length = 0;
                try
                {
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(BaseUrl + "/api/v1/knowledge-chat/" + sessionId);
                    AppSettings.ApplyLoopbackNoProxy(req);
                    req.Method = "POST";
                    req.ContentType = "application/json";
                    req.Accept = "text/event-stream";
                    req.KeepAlive = false;
                    req.Timeout = 180000;
                    req.ReadWriteTimeout = 180000;
                    if (!string.IsNullOrEmpty(_token))
                        req.Headers["Authorization"] = "Bearer " + _token;

                    using (CancellationTokenRegistration registration = cancel.Register(delegate
                    {
                        try { req.Abort(); } catch { }
                    }))
                    {
                        req.ContentLength = data.Length;
                        using (Stream rs = req.GetRequestStream()) rs.Write(data, 0, data.Length);

                        using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                        using (Stream stream = resp.GetResponseStream())
                        {
                            SseChatClient sse = new SseChatClient();
                            sse.ReadFrames(stream, delegate(ChatFrame f)
                            {
                                if (f == null) return;
                                string rt = f.ResponseType == null ? "" : f.ResponseType;
                                if (rt == "references")
                                {
                                    if (f.KnowledgeReferences != null) ans.Sources = f.KnowledgeReferences;
                                }
                                else if (rt == "answer")
                                {
                                    if (f.Content != null) sb.Append(f.Content);
                                }
                                else if (rt == "error")
                                {
                                    ans.HasError = true;
                                    ans.ErrorMessage = f.Content == null ? "模型调用失败" : f.Content;
                                }
                                else if (rt == "aborted")
                                {
                                    ans.Aborted = true;
                                    ans.AbortReason = string.IsNullOrEmpty(f.Content) ? "网络中断" : f.Content;
                                }
                                if (onFrame != null) onFrame(f);
                            }, cancel);
                        }
                    }
                }
                catch (WebException wex)
                {
                    if (!cancel.IsCancellationRequested)
                    {
                        if (sb.Length == 0 && attempt == 0)
                        {
                            ans.Aborted = true;
                            ans.AbortReason = DescribeWebException("连接中断", wex);
                        }
                        else
                        {
                            ans.HasError = true;
                            if (wex.Status == WebExceptionStatus.Timeout)
                                ans.ErrorMessage = "请求超时，请稍后重试";
                            else
                                ans.ErrorMessage = DescribeWebException("模型调用失败", wex);
                        }
                    }
                }
                catch (Exception ex)
                {
                    if (!cancel.IsCancellationRequested)
                    {
                        ans.HasError = true;
                        ans.ErrorMessage = ex.Message;
                    }
                }

                ans.Text = sb.ToString();
                if (ans.Aborted && sb.Length == 0 && !cancel.IsCancellationRequested && attempt == 0)
                {
                    if (cancel.WaitHandle.WaitOne(350)) break;
                    continue;
                }
                break;
            }
            return ans;
        }

        /// <summary>
        /// 测试连接：对模型服务发一次最小可用性请求（GET /models），按原因区分文案。
        /// </summary>
        public TestResult TestConnection(string baseUrl, string apiKey, string chatModel)
        {
            TestResult tr = new TestResult();
            string url = (baseUrl == null ? "" : baseUrl.TrimEnd('/')) + "/models";
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                AppSettings.ApplyLoopbackNoProxy(req);
                req.Method = "GET";
                req.Accept = "application/json";
                req.Timeout = 8000;
                if (!string.IsNullOrEmpty(apiKey))
                    req.Headers["Authorization"] = "Bearer " + apiKey;

                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream rs = resp.GetResponseStream())
                using (StreamReader sr = new StreamReader(rs, Encoding.UTF8))
                {
                    string body = sr.ReadToEnd();
                    if (resp.StatusCode == HttpStatusCode.OK)
                    {
                        if (string.IsNullOrEmpty(chatModel) || body.IndexOf(chatModel, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            tr.Ok = true;
                            tr.Kind = "ok";
                            tr.Message = "连接成功，" + chatModel + " 可用";
                        }
                        else
                        {
                            tr.Ok = false;
                            tr.Kind = "model_missing";
                            tr.Message = "模型 " + chatModel + " 不可用，请更换模型";
                        }
                    }
                    else
                    {
                        tr.Ok = false;
                        tr.Kind = "unreachable";
                        tr.Message = "服务地址无法访问，请检查网络或地址";
                    }
                }
            }
            catch (WebException wex)
            {
                tr.Ok = false;
                if (wex.Status == WebExceptionStatus.Timeout)
                {
                    tr.Kind = "timeout";
                    tr.Message = "连接超时，请检查网络或服务地址";
                }
                else
                {
                    HttpWebResponse r = wex.Response as HttpWebResponse;
                    int code = r == null ? 0 : (int)r.StatusCode;
                    if (code == 401 || code == 403)
                    {
                        tr.Kind = "bad_key";
                        tr.Message = "密钥无效，请检查访问密钥";
                    }
                    else
                    {
                        tr.Kind = "unreachable";
                        tr.Message = "服务地址无法访问，请检查网络或地址";
                    }
                    if (r != null) r.Close();
                }
            }
            catch (Exception)
            {
                tr.Ok = false;
                tr.Kind = "unreachable";
                tr.Message = "服务地址无法访问，请检查网络或地址";
            }
            return tr;
        }

        // 统计用：列出知识库内文档。
        // 引擎返回对象包数组：{"data":[...],"total":N,"page":...,"success":true}。
        // 注意：不能直接把整个响应反序列化成 List<KbDocument>（那会得到空表并掩盖真实数据）。
        public List<KbDocument> ListKnowledge(string kbId)
        {
            List<KbDocument> list = new List<KbDocument>();
            for (int page = 1; page <= 1000; page++)
            {
                string resp = GetJson("/api/v1/knowledge-bases/" + Uri.EscapeDataString(kbId) +
                    "/knowledge?page=" + page + "&page_size=100", null);
                if (string.IsNullOrEmpty(resp)) throw new InvalidDataException("引擎返回的知识库文档列表为空");
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(KbListWrapper));
                using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(resp)))
                {
                    KbListWrapper w = (KbListWrapper)ser.ReadObject(ms);
                    List<KbDocument> batch = w == null ? null : (w.Data ?? w.Items);
                    if (batch == null) throw new InvalidDataException("引擎返回的知识库文档列表格式无法识别");
                    if (batch.Count == 0) break;
                    list.AddRange(batch);
                    if (batch.Count < 100) break;
                }
            }
            return list;
        }

        // 上传 Markdown 文件到知识库（multipart）。
        // 引擎返回 {"data":{"id":"...","parse_status":"pending",...},"success":true}，返回新建文档的 id。
        public string UploadMarkdown(string filePath, string kbId)
        {
            return UploadMarkdown(filePath, kbId, CancellationToken.None);
        }

        public string UploadMarkdown(string filePath, string kbId, CancellationToken cancel)
        {
            return UploadMarkdown(filePath, kbId, Path.GetFileName(filePath), cancel);
        }

        public string UploadMarkdown(string filePath, string kbId, string relativePath, CancellationToken cancel)
        {
            string boundary = "----NoteRAG" + Guid.NewGuid().ToString("N");
            StringBuilder sb = new StringBuilder();
            string fileName = Path.GetFileName(filePath);
            sb.Append("--").Append(boundary).Append("\r\n");
            sb.Append("Content-Disposition: form-data; name=\"file\"; filename=\"").Append(fileName).Append("\"\r\n");
            sb.Append("Content-Type: text/markdown\r\n\r\n");

            byte[] head = Encoding.UTF8.GetBytes(sb.ToString());
            byte[] content = File.ReadAllBytes(filePath);
            byte[] customName = Encoding.UTF8.GetBytes("\r\n--" + boundary + "\r\n" +
                "Content-Disposition: form-data; name=\"fileName\"\r\n\r\n" +
                (relativePath ?? fileName).Replace('\\', '/') + "\r\n");
            byte[] tail = Encoding.UTF8.GetBytes("--" + boundary + "--\r\n");

            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(BaseUrl + "/api/v1/knowledge-bases/" + kbId + "/knowledge/file");
            AppSettings.ApplyLoopbackNoProxy(req);
            req.Method = "POST";
            req.ContentType = "multipart/form-data; boundary=" + boundary;
            req.Headers["Authorization"] = "Bearer " + _token;
            req.Timeout = 300000;
            req.ContentLength = head.Length + content.Length + customName.Length + tail.Length;

            using (CancellationTokenRegistration registration = cancel.Register(delegate
            {
                try { req.Abort(); } catch { }
            }))
            {
                using (Stream s = req.GetRequestStream())
                {
                    cancel.ThrowIfCancellationRequested();
                    s.Write(head, 0, head.Length);
                    s.Write(content, 0, content.Length);
                    s.Write(customName, 0, customName.Length);
                    s.Write(tail, 0, tail.Length);
                }
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream rs = resp.GetResponseStream())
                using (StreamReader sr = new StreamReader(rs, Encoding.UTF8))
                {
                    string body = sr.ReadToEnd();
                    return ExtractJsonString(body, "id");
                }
            }
        }

        public void DeleteKnowledge(string id)
        {
            Request("/api/v1/knowledge/" + Uri.EscapeDataString(id), "DELETE", null, null);
        }

        public void ReparseKnowledge(string id)
        {
            PostJson("/api/v1/knowledge/" + Uri.EscapeDataString(id) + "/reparse", "{}", null);
        }

        // 查询单篇文档的真实处理状态（灌库后回查）。
        // 引擎返回 {"data":{"parse_status":"completed|failed|...","error_message":"...",...},"success":true}。
        public DocStatus GetDocumentStatus(string knowledgeId)
        {
            return GetDocumentStatus(knowledgeId, CancellationToken.None);
        }

        public DocStatus GetDocumentStatus(string knowledgeId, CancellationToken cancel)
        {
            DocStatus st = new DocStatus();
            try
            {
                string resp = Request("/api/v1/knowledge/" + Uri.EscapeDataString(knowledgeId),
                    "GET", null, null, 8000, cancel);
                st.ParseStatus = ExtractJsonString(resp, "parse_status");
                st.ErrorMessage = ExtractJsonString(resp, "error_message");
                st.Title = ExtractJsonString(resp, "title");
                st.FileName = ExtractJsonString(resp, "file_name");
            }
            catch (Exception ex)
            {
                if (!cancel.IsCancellationRequested) st.ErrorMessage = ex.Message;
            }
            return st;
        }

        // ---- 模型登记（缺陷 D）----
        // 缺陷 D 根因：应用从未向引擎登记任何 chat / embedding 模型，导致 KB 的
        // embedding_model_id 为空，灌库时引擎报 "model ID cannot be empty"。
        // 下面用结构化反序列化解析 GET /api/v1/models，全程不做依赖字段顺序的字符串扫描。

        // 列出当前空间已登记的模型。引擎返回对象包数组：{"data":[{...}],"success":true}
        public List<ModelInfo> ListModels()
        {
            List<ModelInfo> list = new List<ModelInfo>();
            try
            {
                string resp = GetJson("/api/v1/models", null);
                if (string.IsNullOrEmpty(resp)) return list;
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(ModelListWrapper));
                using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(resp)))
                {
                    ModelListWrapper w = (ModelListWrapper)ser.ReadObject(ms);
                    if (w != null && w.Data != null) return w.Data;
                }
            }
            catch { }
            return list;
        }

        // 引擎自述的部署能力。仅在排查"索引成功但检索永远为空"时使用。
        public EngineCapabilities GetEngineCapabilities()
        {
            EngineCapabilities c = new EngineCapabilities();
            try
            {
                string resp = GetJson("/api/v1/system/info", null);
                if (string.IsNullOrEmpty(resp)) return c;
                c.Reachable = true;
                c.Edition = ExtractJsonString(resp, "edition");
                c.KeywordIndexEngine = ExtractJsonString(resp, "keyword_index_engine");
                c.VectorStoreEngine = ExtractJsonString(resp, "vector_store_engine");
            }
            catch { }
            return c;
        }

        // 按 (type, name) 查找已登记模型 id（忽略大小写）；不存在返回 ""。        // type 传空串表示只按 name 匹配。
        public string FindModel(string type, string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            List<ModelInfo> models = ListModels();
            for (int i = 0; i < models.Count; i++)
            {
                ModelInfo m = models[i];
                if (m == null) continue;
                bool typeOk = string.IsNullOrEmpty(type) ||
                              string.Equals(m.Type, type, StringComparison.OrdinalIgnoreCase);
                if (typeOk && string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase))
                    return m.Id == null ? "" : m.Id;
            }
            return "";
        }

        // 登记一个模型，返回新 id。source 固定 remote；dimension>0 时写入 embedding_parameters。
        public string CreateModel(string name, string type, string baseUrl, string apiKey,
                                  string provider, int dimension)
        {
            return CreateModel(name, type, "remote", baseUrl, apiKey, provider, dimension);
        }

        public string CreateModel(string name, string type, string source, string baseUrl, string apiKey,
                                  string provider, int dimension)
        {
            StringBuilder body = new StringBuilder();
            body.Append("{");
            body.Append("\"name\":\"").Append(JsonEscape(name)).Append("\",");
            body.Append("\"display_name\":\"").Append(JsonEscape(name)).Append("\",");
            body.Append("\"type\":\"").Append(JsonEscape(type)).Append("\",");
            body.Append("\"source\":\"").Append(JsonEscape(source)).Append("\",");
            body.Append("\"description\":\"NoteRAG 自动登记\",");
            body.Append("\"parameters\":{");
            body.Append("\"base_url\":\"").Append(JsonEscape(baseUrl)).Append("\",");
            body.Append("\"api_key\":\"").Append(JsonEscape(apiKey)).Append("\",");
            body.Append("\"provider\":\"").Append(JsonEscape(provider)).Append("\",");
            body.Append("\"interface_type\":\"\"");
            if (dimension > 0)
                body.Append(",\"embedding_parameters\":{\"dimension\":").Append(dimension)
                    .Append(",\"truncate_prompt_tokens\":0,\"supports_dimension_override\":false}");
            body.Append("}}");

            string resp;
            try { resp = PostJson("/api/v1/models", body.ToString(), null); }
            catch (WebException ex)
            {
                throw new InvalidOperationException(DescribeWebException("登记模型「" + name + "」失败", ex), ex);
            }
            if (string.IsNullOrEmpty(resp)) return "";
            try
            {
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(ModelCreateWrapper));
                using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(resp)))
                {
                    ModelCreateWrapper w = (ModelCreateWrapper)ser.ReadObject(ms);
                    if (w != null && w.Data != null && w.Data.Id != null) return w.Data.Id;
                }
            }
            catch { }
            return "";
        }

        private void UpdateModelEndpoint(string id, string name, string type, string source, string baseUrl,
                                         string provider, int dimension)
        {
            StringBuilder body = new StringBuilder();
            body.Append("{\"name\":\"").Append(JsonEscape(name)).Append("\",\"type\":\"")
                .Append(JsonEscape(type)).Append("\",\"source\":\"").Append(JsonEscape(source))
                .Append("\",\"description\":\"NoteRAG 自动登记\",\"parameters\":{")
                .Append("\"base_url\":\"").Append(JsonEscape(baseUrl)).Append("\",\"provider\":\"")
                .Append(JsonEscape(provider)).Append("\",\"interface_type\":\"\"");
            if (dimension > 0)
                body.Append(",\"embedding_parameters\":{\"dimension\":").Append(dimension)
                    .Append(",\"truncate_prompt_tokens\":0,\"supports_dimension_override\":false}");
            body.Append("}}");
            try { Request("/api/v1/models/" + Uri.EscapeDataString(id), "PUT", body.ToString(), null); }
            catch (WebException ex)
            {
                throw new InvalidOperationException(DescribeWebException("更新模型「" + name + "」配置失败", ex), ex);
            }
        }

        private void UpdateModelCredential(string id, string apiKey)
        {
            if (string.IsNullOrEmpty(apiKey)) return;
            string body = "{\"api_key\":\"" + JsonEscape(apiKey) + "\"}";
            Request("/api/v1/models/" + Uri.EscapeDataString(id) + "/credentials", "PUT", body, null);
        }

        private void ClearModelCredential(string id)
        {
            Request("/api/v1/models/" + Uri.EscapeDataString(id) + "/credentials/api_key", "DELETE", null, null);
        }

        private static bool SameUrl(string a, string b)
        {
            return string.Equals((a ?? "").Trim().TrimEnd('/'), (b ?? "").Trim().TrimEnd('/'), StringComparison.OrdinalIgnoreCase);
        }

        // 幂等登记：确保 chat(KnowledgeQA) 与 embedding 两个模型都存在。
        // 关键：先 GET /api/v1/models 按 (type,name) 命中已存在的行，命中即复用其 id，
        // 缺失才 POST —— 因此连调多次不会产生重复行。
        // 对话模型与嵌入模型**各自独立传参**（地址/密钥分开）：真实部署里「对话服务」与
        // 「嵌入服务」几乎不会是同一家（如对话用 DeepSeek、向量用阿里云百炼/硅基流动），
        // 若共用一组地址密钥，嵌入向量化必然打到错的服务上。
        public EnsuredModels EnsureModels(string chatBaseUrl, string chatApiKey,
                                          string embedBaseUrl, string embedApiKey,
                                          string provider, string chatModelName,
                                          string embeddingModelName, int embeddingDimension)
        {
            EnsuredModels r = new EnsuredModels();

            r.ChatModelId = FindModel("KnowledgeQA", chatModelName);
            if (string.IsNullOrEmpty(r.ChatModelId))
                r.ChatModelId = CreateModel(chatModelName, "KnowledgeQA", chatBaseUrl, chatApiKey, provider, 0);

            List<ModelInfo> models = ListModels();
            ModelInfo embedding = null;
            for (int i = 0; i < models.Count; i++)
                if (models[i] != null && string.Equals(models[i].Type, "Embedding", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(models[i].Name, embeddingModelName, StringComparison.OrdinalIgnoreCase)) { embedding = models[i]; break; }
            r.EmbeddingModelId = embedding == null ? "" : (embedding.Id ?? "");
            if (string.IsNullOrEmpty(r.EmbeddingModelId))
                r.EmbeddingModelId = CreateModel(embeddingModelName, "Embedding", embedBaseUrl, embedApiKey, provider, embeddingDimension);
            else
            {
                int oldDimension = embedding.Parameters == null || embedding.Parameters.EmbeddingParameters == null ? 0 : embedding.Parameters.EmbeddingParameters.Dimension;
                string oldProvider = embedding.Parameters == null ? "" : embedding.Parameters.Provider;
                bool endpointChanged = !SameUrl(embedding.Parameters == null ? "" : embedding.Parameters.BaseUrl, embedBaseUrl);
                if (endpointChanged ||
                    !string.Equals(oldProvider, provider, StringComparison.OrdinalIgnoreCase) || oldDimension != embeddingDimension)
                    UpdateModelEndpoint(r.EmbeddingModelId, embeddingModelName, "Embedding", "remote", embedBaseUrl, provider, embeddingDimension);
                if (!string.IsNullOrEmpty(embedApiKey)) UpdateModelCredential(r.EmbeddingModelId, embedApiKey);
                else if (endpointChanged && !string.IsNullOrEmpty(_settings.EmbeddingApiBase)) ClearModelCredential(r.EmbeddingModelId);
            }

            return r;
        }

        // 便捷入口：用当前设置登记/复用 chat + embedding 两个模型，返回 embedding 模型 id。
        // KB 创建/绑定时必须用「模型 id」而非模型名（缺陷 D：此前误传设置里的模型名，
        // 导致 KB 的 embedding_model_id 落不到真实模型 → 灌库时报 "model ID cannot be empty"）。
        // 关键：模型行的 name 不是展示标签，而是真正发给厂商的模型标识，必须填真实模型名。
        public string EnsureEmbeddingModel()
        {
            if (_settings.UseLocalEmbedding)
                return EnsureLocalEmbeddingModel();

            // DeepSeek 提供聊天/推理 API，但不是 embeddings 服务。不能把聊天地址或密钥
            // 伪装成嵌入配置，否则文档表面解析成功，实际无法生成可检索向量。
            string embedBase = _settings.EmbeddingApiBase;
            if (string.IsNullOrWhiteSpace(embedBase) && IsDeepSeekEndpoint(_settings.LlmApiBase))
                throw new InvalidOperationException("当前对话服务是 DeepSeek，它不提供文本向量嵌入接口。请到「设置 - 高级设置」配置独立的嵌入服务地址、模型和密钥（需兼容 OpenAI Embeddings API），保存后重新索引笔记；否则只能看到文档目录，无法检索笔记正文。");
            if (string.IsNullOrWhiteSpace(embedBase)) embedBase = _settings.LlmApiBase;
            string embedKey = _settings.EmbeddingApiKey;
            if (string.IsNullOrWhiteSpace(embedKey) && SameUrl(embedBase, _settings.LlmApiBase) && !IsDeepSeekEndpoint(_settings.LlmApiBase))
                embedKey = _settings.LlmApiKey;

            EnsuredModels m = EnsureModels(
                _settings.LlmApiBase,
                _settings.LlmApiKey,
                embedBase,
                embedKey,
                "openai",
                _settings.ChatModel,
                _settings.EmbeddingModel,
                _settings.EmbeddingDimension);
            return m.EmbeddingModelId;
        }

        /// <summary>
        /// 只读：按当前设置里配置的嵌入模型名，去引擎里找它的模型 id；找不到返回空串。
        /// 与 EnsureEmbeddingModel 的区别是**不写库**——知识库页只是"看一眼统计"，
        /// 不该因为打开页面就在引擎里登记模型或改端点。
        /// </summary>
        public string FindEmbeddingModelId()
        {
            try
            {
                string modelName = string.IsNullOrWhiteSpace(_settings.EmbeddingModel)
                    ? "Qwen3-Embedding-0.6B" : _settings.EmbeddingModel.Trim();
                List<ModelInfo> models = ListModels();
                for (int i = 0; i < models.Count; i++)
                {
                    ModelInfo m = models[i];
                    if (m == null) continue;
                    if (!string.Equals(m.Type, "Embedding", StringComparison.OrdinalIgnoreCase)) continue;
                    if (!string.Equals(m.Name, modelName, StringComparison.OrdinalIgnoreCase)) continue;
                    return m.Id ?? "";
                }
            }
            catch { }
            return "";
        }

        public string EnsureLocalEmbeddingModel()
        {            string modelName = string.IsNullOrWhiteSpace(_settings.EmbeddingModel) ? "Qwen3-Embedding-0.6B" : _settings.EmbeddingModel.Trim();
            List<ModelInfo> models = ListModels();
            ModelInfo embedding = null;
            for (int i = 0; i < models.Count; i++)
                if (models[i] != null && string.Equals(models[i].Type, "Embedding", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(models[i].Name, modelName, StringComparison.OrdinalIgnoreCase)) { embedding = models[i]; break; }

            string id = embedding == null ? "" : (embedding.Id ?? "");
            string localBase = string.IsNullOrWhiteSpace(_settings.LocalEmbeddingBaseUrl) ? "http://127.0.0.1:12180/v1" : _settings.LocalEmbeddingBaseUrl.TrimEnd('/');
            if (string.IsNullOrEmpty(id))
                id = CreateModel(modelName, "Embedding", "remote", localBase, "", "openai", _settings.EmbeddingDimension);
            else if (!string.Equals(embedding.Source, "remote", StringComparison.OrdinalIgnoreCase) ||
                     !string.Equals(embedding.Parameters == null ? "" : embedding.Parameters.Provider, "openai", StringComparison.OrdinalIgnoreCase) ||
                     !SameUrl(embedding.Parameters == null ? "" : embedding.Parameters.BaseUrl, localBase) ||
                     (embedding.Parameters != null && embedding.Parameters.EmbeddingParameters != null &&
                      embedding.Parameters.EmbeddingParameters.Dimension != _settings.EmbeddingDimension))
            {
                UpdateModelEndpoint(id, modelName, "Embedding", "remote", localBase, "openai", _settings.EmbeddingDimension);
            }
            return id;
        }

        private static bool IsDeepSeekEndpoint(string value)
        {
            return !string.IsNullOrEmpty(value) && value.IndexOf("api.deepseek.com", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        // ---- HTTP 基础 ----
        private string PostJson(string path, string json, string token)
        {
            return Request(path, "POST", json, token);
        }

        private string GetJson(string path, string token)
        {
            return Request(path, "GET", null, token);
        }

        private string Request(string path, string method, string json, string token)
        {
            return Request(path, method, json, token, 300000, CancellationToken.None);
        }

        private string Request(string path, string method, string json, string token,
            int timeoutMs, CancellationToken cancel)
        {
            string useToken = token;
            if (useToken == null) useToken = _token;
            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(BaseUrl + path);
            AppSettings.ApplyLoopbackNoProxy(req);
            req.Method = method;
            req.Timeout = timeoutMs;
            req.ReadWriteTimeout = timeoutMs;
            req.Accept = "application/json";
            if (!string.IsNullOrEmpty(useToken))
                req.Headers["Authorization"] = "Bearer " + useToken;
            using (CancellationTokenRegistration registration = cancel.Register(delegate
            {
                try { req.Abort(); } catch { }
            }))
            {
                if (!string.IsNullOrEmpty(json))
                {
                    req.ContentType = "application/json";
                    byte[] data = Encoding.UTF8.GetBytes(json);
                    req.ContentLength = data.Length;
                    using (Stream s = req.GetRequestStream()) s.Write(data, 0, data.Length);
                }
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream rs = resp.GetResponseStream())
                using (StreamReader sr = new StreamReader(rs, Encoding.UTF8))
                {
                    return sr.ReadToEnd();
                }
            }
        }

        private static string DescribeWebException(string prefix, WebException ex)
        {
            HttpWebResponse response = ex.Response as HttpWebResponse;
            if (response == null)
            {
                if (ex.Status == WebExceptionStatus.Timeout)
                    return prefix + "（连接超时，请检查服务状态与网络）";
                return prefix + "（" + ex.Message + "）";
            }
            int status = (int)response.StatusCode;
            string body = ReadResponseBody(response);
            if (status == 401 || status == 403)
                return DescribeHttpFailure(prefix + "（访问被拒绝，请检查密钥与账号权限）", status, body, ex);
            if (status == 404)
                return DescribeHttpFailure(prefix + "（接口或资源不存在）", status, body, ex);
            if (status == 429)
                return DescribeHttpFailure(prefix + "（服务请求过于频繁）", status, body, ex);
            if (status >= 500)
                return DescribeHttpFailure(prefix + "（服务暂时不可用）", status, body, ex);
            return DescribeHttpFailure(prefix, status, body, ex);
        }

        private static string DescribeHttpFailure(string prefix, int status, string body, Exception inner)
        {
            string detail = ExtractErrorText(body);
            return prefix + "（HTTP " + status + "）" + (string.IsNullOrEmpty(detail) ? "" : "：" + detail);
        }

        private static string ReadResponseBody(HttpWebResponse response)
        {
            if (response == null) return "";
            try
            {
                using (Stream stream = response.GetResponseStream())
                using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                {
                    char[] buffer = new char[2048];
                    int count = reader.Read(buffer, 0, buffer.Length);
                    return count <= 0 ? "" : new string(buffer, 0, count);
                }
            }
            catch { return ""; }
            finally { try { response.Close(); } catch { } }
        }

        private static string ExtractErrorText(string body)
        {
            if (string.IsNullOrWhiteSpace(body)) return "";
            string[] keys = new string[] { "message", "error", "detail", "msg" };
            for (int i = 0; i < keys.Length; i++)
            {
                string value = ExtractJsonString(body, keys[i]);
                if (!string.IsNullOrWhiteSpace(value)) return value.Length > 300 ? value.Substring(0, 300) : value;
            }
            string trimmed = body.Trim();
            if (trimmed.StartsWith("<", StringComparison.Ordinal)) return "";
            return trimmed.Length > 300 ? trimmed.Substring(0, 300) : trimmed;
        }

        // ---- 简易 JSON 工具（避免额外依赖）----
        // 提取 "key" : "value" 中的 value（允许 key 与冒号、冒号与取值引号之间存在空白）。
        private static string ExtractJsonString(string json, string key)
        {
            if (json == null) return "";
            string needle = "\"" + key + "\"";
            int i = json.IndexOf(needle, StringComparison.OrdinalIgnoreCase);
            if (i < 0) return "";
            i += needle.Length;
            // 跳过 key 与冒号之间的空白
            while (i < json.Length && IsJsonWhitespace(json[i])) i++;
            if (i >= json.Length || json[i] != ':') return "";
            i++;
            // 跳过冒号与取值引号之间的空白
            while (i < json.Length && IsJsonWhitespace(json[i])) i++;
            if (i >= json.Length || json[i] != '"') return "";
            i++;
            StringBuilder sb = new StringBuilder();
            while (i < json.Length)
            {
                char c = json[i];
                if (c == '\\' && i + 1 < json.Length) { sb.Append(json[i + 1]); i += 2; continue; }
                if (c == '"') break;
                sb.Append(c);
                i++;
            }
            return sb.ToString();
        }

        private static bool IsJsonWhitespace(char c)
        {
            return c == ' ' || c == '\t' || c == '\r' || c == '\n';
        }

        /// <summary>
        /// JSON 字符串转义（RFC 8259 全量）。
        ///
        /// ★ 0.5.33 修复 ★ 旧实现只替换 `\` 和 `"`，不处理换行/制表符等控制字符。
        /// 而 ChatGrounding.BuildQuery 产出的接地请求体**必然含换行**（指令行、证据分隔、
        /// `<用户问题>` 标签各占一行）。于是"检索到正文"时请求体变成非法 JSON，
        /// 引擎直接 HTTP 400 —— 用户看到的是"出错"，表现出来就是"AI 看不到笔记正文"。
        /// 这条链路上任何一处新增多行文本都会再次踩到，所以这里必须按标准补全，
        /// 不能只针对换行打补丁。
        /// </summary>
        internal static string JsonEscape(string s)
        {
            if (s == null) return "";
            StringBuilder sb = new StringBuilder(s.Length + 16);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < ' ')
                        {
                            sb.Append("\\u").Append(((int)c).ToString("x4"));
                        }
                        else if (char.IsHighSurrogate(c) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1]))
                        {
                            // 成对代理原样保留：UTF-8 编码后是合法字符（emoji 等）
                            sb.Append(c).Append(s[i + 1]);
                            i++;
                        }
                        else if (char.IsSurrogate(c))
                        {
                            // 孤立代理无法编码成合法 UTF-8，替换为 U+FFFD 而不是让引擎报解析错误
                            sb.Append('\uFFFD');
                        }
                        else
                        {
                            sb.Append(c);
                        }
                        break;
                }
            }
            return sb.ToString();
        }

        /// <summary>
        /// 对话请求体的唯一构造入口。
        /// 单列出来是为了让测试能直接断言"这段文本是合法 JSON"——
        /// 旧版缺陷正好长在 BuildQuery 与 HTTP 请求之间的接缝上，两边各自都测过，接缝没人测。
        /// </summary>
        internal static string BuildChatRequestBody(string query, string kbId)
        {
            return "{\"query\":\"" + JsonEscape(query) +
                   "\",\"knowledge_base_ids\":[\"" + JsonEscape(kbId) +
                   "\"],\"channel\":\"api\"}";
        }
    }
}
