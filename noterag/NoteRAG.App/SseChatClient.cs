using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace NoteRAG.App
{
    public delegate void FrameHandler(ChatFrame frame);

    /// <summary>
    /// SSE 逐行分帧 + 逐帧 JSON 解析工具。
    /// 引擎返回 text/event-stream：事件名固定 message，真正类型在 JSON 体的 response_type 字段。
    /// 逐行读取以支持流式刷新（现有 ReadToEnd() 会阻塞到整轮结束）。
    /// </summary>
    public class SseChatClient
    {
        public void ReadFrames(Stream stream, FrameHandler frameHandler, CancellationToken cancel)
        {
            if (stream == null) return;
            using (StreamReader sr = new StreamReader(stream, Encoding.UTF8))
            {
                StringBuilder data = new StringBuilder();
                Exception readError = null;
                while (true)
                {
                    if (cancel.IsCancellationRequested) break;

                    string line;
                    try { line = sr.ReadLine(); }
                    catch (IOException ex)
                    {
                        if (!cancel.IsCancellationRequested) readError = ex;
                        break;
                    }
                    catch (ObjectDisposedException ex)
                    {
                        if (!cancel.IsCancellationRequested) readError = ex;
                        break;
                    }
                    catch (InvalidOperationException ex)
                    {
                        if (!cancel.IsCancellationRequested) readError = ex;
                        break;
                    }
                    if (line == null) break;

                    // 空行 = 一帧结束
                    if (line.Length == 0)
                    {
                        if (data.Length > 0)
                        {
                            Dispatch(data.ToString(), frameHandler);
                            data.Length = 0;
                        }
                        continue;
                    }

                    if (line[0] == ':') continue; // SSE 注释

                    int colon = line.IndexOf(':');
                    if (colon <= 0) continue;
                    string field = line.Substring(0, colon);
                    string value = line.Substring(colon + 1);
                    if (value.Length > 0 && value[0] == ' ') value = value.Substring(1);

                    if (field == "data")
                    {
                        if (data.Length > 0) data.Append("\n");
                        data.Append(value);
                    }
                    // event: / id: / retry: 忽略
                }
                if (readError != null)
                {
                    if (data.Length > 0) Dispatch(data.ToString(), frameHandler);
                    if (frameHandler != null)
                    {
                        frameHandler(new ChatFrame
                        {
                            ResponseType = "aborted",
                            Content = string.IsNullOrEmpty(readError.Message) ? "网络流意外中断" : readError.Message
                        });
                    }
                }
                else if (!cancel.IsCancellationRequested && data.Length > 0)
                {
                    Dispatch(data.ToString(), frameHandler);
                }
            }
        }

        private void Dispatch(string payload, FrameHandler frameHandler)
        {
            if (frameHandler == null) return;
            ChatFrame f = ParseFrame(payload);
            if (f != null) frameHandler(f);
        }

        public ChatFrame ParseFrame(string json)
        {
            if (string.IsNullOrEmpty(json)) return null;
            try
            {
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(ChatFrame));
                using (MemoryStream ms = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                {
                    return (ChatFrame)ser.ReadObject(ms);
                }
            }
            catch { return null; }
        }
    }

    /// <summary>
    /// 直连 OpenAI 兼容 / Ollama 流式对话解析器：
    /// 1) 使用 IList 兼容 JavaScriptSerializer 反序列化的 ArrayList（修复此前 `as object[]` 恒为 null 导致返回空内容的问题）；
    /// 2) 兼容 delta.content、delta.reasoning_content 与非流式 message.content；
    /// 3) 对服务端 error.message 做明确透传，避免静默显示“(未返回内容)”。
    /// </summary>
    public static class DirectLlmSseParser
    {
        private static readonly JavaScriptSerializer _js = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

        public static string ExtractDeltaContent(string json)
        {
            string dummyErr;
            string dummyReasoning;
            return ExtractDeltaContent(json, out dummyReasoning, out dummyErr);
        }

        public static string ExtractDeltaContent(string json, out string reasoningPiece, out string errorMsg)
        {
            reasoningPiece = "";
            errorMsg = "";
            if (string.IsNullOrWhiteSpace(json)) return "";
            try
            {
                IDictionary obj = _js.DeserializeObject(json) as IDictionary;
                if (obj == null) return "";

                if (obj.Contains("error"))
                {
                    IDictionary errObj = obj["error"] as IDictionary;
                    if (errObj != null && errObj.Contains("message") && errObj["message"] != null)
                        errorMsg = Convert.ToString(errObj["message"]);
                    else if (obj["error"] != null)
                        errorMsg = Convert.ToString(obj["error"]);
                    if (!string.IsNullOrEmpty(errorMsg)) return "";
                }

                if (!obj.Contains("choices")) return "";
                IList choices = obj["choices"] as IList;
                if (choices == null || choices.Count == 0) return "";

                IDictionary c0 = choices[0] as IDictionary;
                if (c0 == null) return "";

                if (c0.Contains("delta"))
                {
                    IDictionary delta = c0["delta"] as IDictionary;
                    if (delta != null)
                    {
                        if (delta.Contains("content") && delta["content"] != null)
                            return Convert.ToString(delta["content"]);
                        if (delta.Contains("reasoning_content") && delta["reasoning_content"] != null)
                            reasoningPiece = Convert.ToString(delta["reasoning_content"]);
                    }
                }
                if (c0.Contains("message"))
                {
                    IDictionary msg = c0["message"] as IDictionary;
                    if (msg != null && msg.Contains("content") && msg["content"] != null)
                        return Convert.ToString(msg["content"]);
                }
                if (c0.Contains("text") && c0["text"] != null)
                    return Convert.ToString(c0["text"]);
            }
            catch { }
            return "";
        }

        public static string StreamOpenAiCompatible(string url, string apiKey, string model,
            string systemPrompt, string userPrompt, Action<string> onDelta, CancellationToken token)
        {
            try
            {
                Dictionary<string, object> payload = new Dictionary<string, object>
                {
                    { "model", string.IsNullOrWhiteSpace(model) ? "deepseek-chat" : model.Trim() },
                    { "stream", true },
                    { "messages", new object[]
                        {
                            new Dictionary<string, object> { { "role", "system" }, { "content", systemPrompt ?? "" } },
                            new Dictionary<string, object> { { "role", "user" }, { "content", userPrompt ?? "" } }
                        }
                    }
                };
                string bodyJson = _js.Serialize(payload);
                byte[] bodyBytes = Encoding.UTF8.GetBytes(bodyJson);

                try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { }
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                AppSettings.ApplyLoopbackNoProxy(req);
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.Accept = "text/event-stream";
                req.KeepAlive = false;
                req.Timeout = 180000;
                req.ReadWriteTimeout = 180000;
                if (!string.IsNullOrEmpty(apiKey))
                    req.Headers["Authorization"] = "Bearer " + apiKey.Trim();

                using (CancellationTokenRegistration ctr = token.Register(delegate { try { req.Abort(); } catch { } }))
                {
                    using (Stream rs = req.GetRequestStream())
                        rs.Write(bodyBytes, 0, bodyBytes.Length);

                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (Stream stream = resp.GetResponseStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        StringBuilder fallbackJson = new StringBuilder();
                        StringBuilder reasoningBuf = new StringBuilder();
                        bool emittedContent = false;
                        string line;
                        while ((line = reader.ReadLine()) != null)
                        {
                            token.ThrowIfCancellationRequested();
                            string trimmed = line.Trim();
                            if (trimmed.Length == 0) continue;
                            if (!trimmed.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
                            {
                                fallbackJson.AppendLine(trimmed);
                                continue;
                            }
                            string data = trimmed.Substring(5).Trim();
                            if (data == "[DONE]") break;
                            if (string.IsNullOrEmpty(data)) continue;

                            string reasoningPiece;
                            string errMsg;
                            string piece = ExtractDeltaContent(data, out reasoningPiece, out errMsg);
                            if (!string.IsNullOrEmpty(errMsg)) return errMsg;
                            if (!string.IsNullOrEmpty(piece))
                            {
                                emittedContent = true;
                                if (onDelta != null) onDelta(piece);
                            }
                            else if (!string.IsNullOrEmpty(reasoningPiece))
                            {
                                reasoningBuf.Append(reasoningPiece);
                            }
                        }

                        if (!emittedContent && fallbackJson.Length > 0)
                        {
                            string r2;
                            string e2;
                            string nonStream = ExtractDeltaContent(fallbackJson.ToString(), out r2, out e2);
                            if (!string.IsNullOrEmpty(e2)) return e2;
                            if (!string.IsNullOrEmpty(nonStream))
                            {
                                emittedContent = true;
                                if (onDelta != null) onDelta(nonStream);
                            }
                            else if (!string.IsNullOrEmpty(r2))
                            {
                                reasoningBuf.Append(r2);
                            }
                        }

                        if (!emittedContent && reasoningBuf.Length > 0)
                        {
                            if (onDelta != null) onDelta(reasoningBuf.ToString());
                        }
                    }
                }
                return "";
            }
            catch (OperationCanceledException) { throw; }
            catch (WebException wex)
            {
                if (token.IsCancellationRequested) throw new OperationCanceledException();
                try
                {
                    if (wex.Response != null)
                    {
                        using (StreamReader sr = new StreamReader(wex.Response.GetResponseStream(), Encoding.UTF8))
                        {
                            string errBody = sr.ReadToEnd();
                            if (!string.IsNullOrEmpty(errBody))
                            {
                                string dummyR;
                                string parsedErr;
                                ExtractDeltaContent(errBody, out dummyR, out parsedErr);
                                if (!string.IsNullOrEmpty(parsedErr)) return parsedErr;
                                return wex.Message + " | " + (errBody.Length > 240 ? errBody.Substring(0, 240) : errBody);
                            }
                        }
                    }
                }
                catch { }
                return wex.Message;
            }
            catch (Exception ex) { return ex.Message; }
        }
    }
}
