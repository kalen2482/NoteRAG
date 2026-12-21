using System.Collections.Generic;
using System.Runtime.Serialization;

namespace NoteRAG.App
{
    public class IngestProgress
    {
        public int Done;             // 已处理文件数
        public int Total;            // 总文件数
        public string CurrentFile;   // 当前文件名
        public int Stage;            // 0=扫描 1=解析写入 2=生成索引
        public string StageText;     // 三段文案
        public double Percent;       // 0..100（<0 表示不更新时间条）
    }

    public class IngestFailure
    {
        public string FileName;
        public string Reason;
    }

    public class IngestResult
    {
        public int Ok;
        public int Added;
        public int Updated;
        public int Skipped;
        public int Retried;
        public int Total;
        public List<IngestFailure> Failures;
        public bool Cancelled;
        public double Seconds;

        public IngestResult()
        {
            Failures = new List<IngestFailure>();
        }
    }

    public delegate void IngestProgressHandler(IngestProgress p);

    // ListKnowledge 容错包装：引擎返回对象包数组 {"data": [...]}；兼容 {"items": [...]}
    [DataContract]
    internal class KbListWrapper
    {
        [DataMember(Name = "data")] public List<KbDocument> Data;
        [DataMember(Name = "items")] public List<KbDocument> Items;
    }

    // 知识库元信息（用于按名字定位知识库）。引擎 KB 列表元素含 id / name。
    [DataContract]
    public class KbInfo
    {
        [DataMember(Name = "id")] public string Id { get; set; }
        [DataMember(Name = "name")] public string Name { get; set; }
        // ★ 0.5.33：必须知道这个库是用哪个嵌入模型建的。
        // 旧实现只看名字，于是换了嵌入模型（bge-m3 → Qwen3）之后仍然复用旧库，
        // 新模型的向量被写进旧向量空间 → 检索永远返回空，而界面一切"正常"。
        [DataMember(Name = "embedding_model_id")] public string EmbeddingModelId { get; set; }
    }

    // 知识库列表响应包装：{"data": [ {...} ], "success": true, ...}
    [DataContract]
    internal class KbInfoListWrapper
    {
        [DataMember(Name = "data")] public List<KbInfo> Data;
    }

    // 引擎已登记模型的元信息（用于按 (type,name) 幂等登记）。
    // 引擎 GET /api/v1/models → {"data":[{"id","name","type",...}],"success":true}。
    // 用 DataContract 结构化反序列化：对象内 id/name/type 的先后顺序无关紧要，
    // 也绝不会把 "tenant_id" 误当 "id"（这正是「依赖字段顺序的字符串扫描」的坑）。
    [DataContract]
    public class ModelInfo
    {
        [DataMember(Name = "id")] public string Id;
        [DataMember(Name = "name")] public string Name;
        [DataMember(Name = "type")] public string Type;
        [DataMember(Name = "source")] public string Source;
        [DataMember(Name = "parameters")] public ModelParametersInfo Parameters;
    }

    [DataContract]
    public class ModelParametersInfo
    {
        [DataMember(Name = "base_url")] public string BaseUrl;
        [DataMember(Name = "provider")] public string Provider;
        [DataMember(Name = "interface_type")] public string InterfaceType;
        [DataMember(Name = "embedding_parameters")] public EmbeddingParametersInfo EmbeddingParameters;
    }

    [DataContract]
    public class EmbeddingParametersInfo
    {
        [DataMember(Name = "dimension")] public int Dimension;
    }

    // 模型列表响应包装：{"data":[ {...} ],"success":true}
    [DataContract]
    internal class ModelListWrapper
    {
        [DataMember(Name = "data")] public List<ModelInfo> Data;
    }

    // 单个模型创建响应包装：{"success":true,"data":{... "id":"..."}}
    [DataContract]
    internal class ModelCreateWrapper
    {
        [DataMember(Name = "data")] public ModelInfo Data;
    }

    // EnsureModels() 的结果：登记后拿到的两个模型 id。
    public class EnsuredModels
    {
        public string ChatModelId;       // KnowledgeQA 模型 id
        public string EmbeddingModelId;  // Embedding 模型 id

        public EnsuredModels()
        {
            ChatModelId = "";
            EmbeddingModelId = "";
        }
    }

    // 引擎自述的部署能力（GET /api/v1/system/info）。
    //
    // 为什么需要它：引擎的检索仓储只由环境变量 RETRIEVE_DRIVER 决定是否注册。
    // 没注册时引擎不会报错——解析、分块全部照常完成、状态也是 completed，
    // 只是"写索引"这一步变成空操作，于是检索永远返回空。这属于**沉默失败**，
    // 从界面上完全看不出来。拿这个字段做一次自检，能把沉默失败变成一句人话。
    public class EngineCapabilities
    {
        public bool Reachable;
        public string Edition;
        public string KeywordIndexEngine;   // 未配置 / sqlite / postgres ...
        public string VectorStoreEngine;

        public EngineCapabilities()
        {
            Edition = "";
            KeywordIndexEngine = "";
            VectorStoreEngine = "";
        }

        // 引擎没告诉我们任何检索引擎 → 索引写不进去，检索一定为空。
        public bool RetrievalConfigured
        {
            get
            {
                return Reachable && !IsUnset(KeywordIndexEngine) && !IsUnset(VectorStoreEngine);
            }
        }

        private static bool IsUnset(string v)
        {
            return string.IsNullOrWhiteSpace(v) || v.Trim() == "未配置";
        }
    }

    // 单篇文档的真实处理状态（灌库后回查 GET /api/v1/knowledge/{id}）。
    public class DocStatus
    {
        public string ParseStatus;   // pending/processing/finalizing/completed/failed/cancelled
        public string ErrorMessage;
        public string Title;
        public string FileName;

        public DocStatus()
        {
            ParseStatus = "";
            ErrorMessage = "";
            Title = "";
            FileName = "";
        }
    }
}
