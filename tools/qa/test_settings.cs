using System;
using NoteRAG.App;

class TestSettings
{
    static void Main()
    {
        var s = new SettingsStore().Load();
        Console.WriteLine("EngineExePath = " + s.EngineExePath);
        Console.WriteLine("OneNoteDataDir = " + s.OneNoteDataDir);
        Console.WriteLine("ChatModel      = " + s.ChatModel);
        Console.WriteLine("EmbeddingModel = " + s.EmbeddingModel);
        Console.WriteLine("LlmApiBase     = " + s.LlmApiBase);
        Console.WriteLine("KBName         = " + s.KnowledgeBaseName);
        Console.WriteLine("读取配置: " + (s.EngineExePath.Length > 0 ? "OK" : "失败(返回默认)"));
    }
}
