using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace NoteRAG.App
{
    [DataContract]
    public class ChatHistorySourceDto
    {
        [DataMember] public string Label { get; set; }
        [DataMember] public string PageId { get; set; }
        [DataMember] public string PageHint { get; set; }
        [DataMember] public string RawTitle { get; set; }
        [DataMember] public string Notebook { get; set; }
        [DataMember] public string Section { get; set; }
        [DataMember] public string FilePath { get; set; }
    }

    [DataContract]
    public class ChatHistoryMessageDto
    {
        [DataMember] public string Id { get; set; }
        [DataMember] public string Role { get; set; } // "user" | "ai"
        [DataMember] public string Content { get; set; }
        [DataMember] public bool IsError { get; set; }
        [DataMember] public bool HideActions { get; set; }
        [DataMember] public long TimestampTicks { get; set; }
        [DataMember] public List<ChatHistorySourceDto> Sources { get; set; }
    }

    [DataContract]
    public class ChatHistorySessionDto
    {
        [DataMember] public string Id { get; set; }
        [DataMember] public string EngineSessionId { get; set; }
        [DataMember] public string Title { get; set; }
        [DataMember] public long UpdatedTicks { get; set; }
        [DataMember] public List<ChatHistoryMessageDto> Messages { get; set; }
    }

    [DataContract]
    public class ChatHistoryFileDto
    {
        [DataMember] public string ActiveSessionId { get; set; }
        [DataMember] public List<ChatHistorySessionDto> Sessions { get; set; }
    }

    /// <summary>
    /// 多会话聊天记录本地持久化存储（%LOCALAPPDATA%\NoteRAG\chat_history.json）。
    /// 支持新建会话、自动按首问生成标题、切换历史会话、删除会话与重启自动恢复。
    /// </summary>
    public class ChatHistoryStore
    {
        private const int MaxSessions = 50;
        private readonly string _path;
        private readonly object _lock = new object();

        public ChatHistoryStore()
            : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG", "chat_history.json"))
        {
        }

        public ChatHistoryStore(string filePath)
        {
            _path = filePath;
            try
            {
                string dir = Path.GetDirectoryName(_path);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            }
            catch { }
        }

        public ChatHistoryFileDto Load()
        {
            lock (_lock)
            {
                try
                {
                    if (File.Exists(_path))
                    {
                        DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(ChatHistoryFileDto));
                        using (FileStream fs = File.OpenRead(_path))
                        {
                            ChatHistoryFileDto data = ser.ReadObject(fs) as ChatHistoryFileDto;
                            if (data != null)
                            {
                                if (data.Sessions == null) data.Sessions = new List<ChatHistorySessionDto>();
                                for (int i = 0; i < data.Sessions.Count; i++)
                                {
                                    if (data.Sessions[i].Messages == null)
                                        data.Sessions[i].Messages = new List<ChatHistoryMessageDto>();
                                }
                                return data;
                            }
                        }
                    }
                }
                catch { }
                return new ChatHistoryFileDto { ActiveSessionId = "", Sessions = new List<ChatHistorySessionDto>() };
            }
        }

        public void Save(ChatHistoryFileDto data)
        {
            if (data == null) return;
            lock (_lock)
            {
                try
                {
                    if (data.Sessions == null) data.Sessions = new List<ChatHistorySessionDto>();
                    if (data.Sessions.Count > MaxSessions)
                        data.Sessions.RemoveRange(MaxSessions, data.Sessions.Count - MaxSessions);

                    string tmp = _path + ".tmp";
                    DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(ChatHistoryFileDto));
                    using (FileStream fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        ser.WriteObject(fs, data);
                        fs.Flush(true);
                    }
                    if (File.Exists(_path)) File.Copy(tmp, _path, true);
                    else File.Move(tmp, _path);
                    try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                }
                catch { }
            }
        }

        public static string SummarizeTitle(string firstQuestion)
        {
            if (string.IsNullOrWhiteSpace(firstQuestion)) return "新对话";
            string s = firstQuestion.Trim().Replace("\r", " ").Replace("\n", " ");
            int sep = s.IndexOf("---", StringComparison.Ordinal);
            if (sep > 0) s = s.Substring(0, sep).Trim();
            if (s.Length > 26) s = s.Substring(0, 26) + "…";
            return s;
        }
    }
}
