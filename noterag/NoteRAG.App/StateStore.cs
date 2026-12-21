using System;
using System.IO;
using System.Runtime.Serialization.Json;

namespace NoteRAG.App
{
    // 本地运行态（与 settings.json 分离）：一次性迁移版本标记 + 上次索引时间。
    // 注意：用 long 存 ticks，避免 DateTime 在 DataContractJsonSerializer 下的序列化问题。
    public class StateStoreData
    {
        public int MigrationVersion;
        public long LastIndexTicks;
        public string EmbeddingFingerprint;
        public bool LocalSetupGuideSeen;
        // 0.5.33：记录当前实际使用的知识库 id。换嵌入模型后会新建库，
        // 统计/对话必须认这一个，否则会去读那个已经不再写入的旧库。
        public string KnowledgeBaseId;
        public bool SecretsDpapiMigrated;
        public bool LegacyAdminPasswordRotated;
    }

    public class StateStore
    {
        public const int CurrentMigrationVersion = 1;

        private string _path;

        public int MigrationVersion;
        public DateTime LastIndexTime;
        public string EmbeddingFingerprint = "";
        public bool LocalSetupGuideSeen;
        public string KnowledgeBaseId = "";
        public bool SecretsDpapiMigrated;
        public bool LegacyAdminPasswordRotated;

        /// <summary>
        /// 本次启动前 state.json 是否存在。不存在 = 这台机器上从没跑起过本程序，
        /// 也就是"第一次安装后的第一次启动" —— 首次配置向导只在这一次自动弹出。
        ///
        /// 默认 false（不是首次）：万一读 state.json 抛异常，宁可少弹一次向导，
        /// 也不要每次开机都弹。判"首次"的门槛只有一个：文件真的不存在。
        /// </summary>
        public bool FirstRun;

        public StateStore()
            : this(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NoteRAG"))
        {
        }

        public StateStore(string dir)
        {
            try { Directory.CreateDirectory(dir); } catch { }
            _path = Path.Combine(dir, "state.json");
            LastIndexTime = DateTime.MinValue;
        }

        public void Load()
        {
            try
            {
                if (!File.Exists(_path)) { FirstRun = true; return; }
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(StateStoreData));
                using (FileStream fs = File.OpenRead(_path))
                {
                    StateStoreData d = (StateStoreData)ser.ReadObject(fs);
                    if (d != null)
                    {
                        MigrationVersion = d.MigrationVersion;
                        EmbeddingFingerprint = d.EmbeddingFingerprint ?? "";
                        LocalSetupGuideSeen = d.LocalSetupGuideSeen;
                        KnowledgeBaseId = d.KnowledgeBaseId ?? "";
                        SecretsDpapiMigrated = d.SecretsDpapiMigrated;
                        LegacyAdminPasswordRotated = d.LegacyAdminPasswordRotated;
                        if (d.LastIndexTicks > 0) LastIndexTime = new DateTime(d.LastIndexTicks);
                    }
                }
            }
            catch { }
        }

        public void Save()
        {
            try
            {
                StateStoreData d = new StateStoreData();
                d.MigrationVersion = MigrationVersion;
                d.EmbeddingFingerprint = EmbeddingFingerprint ?? "";
                d.LocalSetupGuideSeen = LocalSetupGuideSeen;
                d.KnowledgeBaseId = KnowledgeBaseId ?? "";
                d.SecretsDpapiMigrated = SecretsDpapiMigrated;
                d.LegacyAdminPasswordRotated = LegacyAdminPasswordRotated;
                d.LastIndexTicks = (LastIndexTime == DateTime.MinValue) ? 0 : LastIndexTime.Ticks;
                DataContractJsonSerializer ser = new DataContractJsonSerializer(typeof(StateStoreData));
                using (FileStream fs = File.Create(_path))
                {
                    ser.WriteObject(fs, d);
                }
            }
            catch { }
        }
    }
}
