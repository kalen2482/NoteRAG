using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using NoteRAG.App;

// 与界面完全相同的索引链路（EngineManager → WeknoraClient → IngestService），
// 只把 UI 去掉，用来验证"索引真的写进了向量、检索真的能命中"。
class IndexHarness
{
    static int Main(string[] args)
    {
        string mode = args.Length > 0 ? args[0] : "index";
        string query = args.Length > 1 ? args[1] : "容器化和 Kubernetes 集群部署";

        AppSettings s = new SettingsStore().Load();
        StateStore st = new StateStore();
        st.Load();
        Console.WriteLine("数据目录 = " + s.OneNoteDataDir);
        Console.WriteLine("嵌入模型 = " + s.EmbeddingModel + " / 本地=" + s.UseLocalEmbedding);

        EngineManager engine = new EngineManager(s);
        if (!engine.IsAlreadyUp())
        {
            Console.WriteLine("启动引擎…");
            engine.Start();
            if (!engine.WaitHealthy(90)) { Console.WriteLine("引擎未就绪: " + engine.LastStartError); return 2; }
        }
        Console.WriteLine("引擎已就绪");

        WeknoraClient client = new WeknoraClient(s);
        client.Login();
        Console.WriteLine("已登录");

        string embId = client.EnsureEmbeddingModel();
        Console.WriteLine("嵌入模型 id = " + embId);

        bool created;
        string kbId = client.EnsureKnowledgeBaseEx(s.KnowledgeBaseName, embId, s.EmbeddingModel, out created);
        Console.WriteLine("知识库 id = " + kbId + " (新建=" + created + ")");
        st.KnowledgeBaseId = kbId;
        st.Save();

        EngineCapabilities caps = client.GetEngineCapabilities();
        Console.WriteLine("检索引擎 = " + caps.KeywordIndexEngine + " / " + caps.VectorStoreEngine +
                          "  configured=" + caps.RetrievalConfigured);

        if (mode == "index")
        {
            IngestService ing = new IngestService(s, client, st);
            IngestResult r = ing.IngestDirectory(s.OneNoteDataDir, kbId,
                delegate (IngestProgress p)
                {
                    Console.WriteLine("  [" + p.Percent.ToString("0") + "%] " + p.StageText + " " +
                        p.CurrentFile + " (" + p.Done + "/" + p.Total + ")");
                }, CancellationToken.None);
            Console.WriteLine("索引完成：新增 " + r.Added + " 更新 " + r.Updated + " 重试 " + r.Retried +
                              " 跳过 " + r.Skipped + " 成功 " + r.Ok + " 失败 " + r.Failures.Count +
                              " 取消 " + r.Cancelled + " 用时 " + r.Seconds.ToString("0.0") + "s");
            for (int i = 0; i < r.Failures.Count; i++)
                Console.WriteLine("  失败: " + r.Failures[i].FileName + " -> " + r.Failures[i].Reason);
        }

        Console.WriteLine("---- 检索测试 ----");
        List<ChatReference> refs = client.SearchKnowledge(query, kbId);
        Console.WriteLine("命中 " + refs.Count + " 条");
        for (int i = 0; i < refs.Count; i++)
        {
            ChatReference c = refs[i];
            string body = c.Content == null ? "" : c.Content.Replace("\r", " ").Replace("\n", " ");
            if (body.Length > 90) body = body.Substring(0, 90);
            Console.WriteLine("  " + (i + 1) + ". " + c.Title + " | " + c.FileName + " | " + body);
        }
        return refs.Count > 0 ? 0 : 1;
    }
}
