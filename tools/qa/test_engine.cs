using System;
using NoteRAG.App;

class TestEngine
{
    static void Main()
    {
        var s = new SettingsStore().Load();
        var eng = new EngineManager(s);
        Console.WriteLine("启动前是否已在运行: " + eng.IsAlreadyUp());
        try
        {
            eng.Start();
            Console.WriteLine("已调用 Start()，等待引擎健康...");
            bool ok = eng.WaitHealthy(45);
            Console.WriteLine("引擎健康检查: " + (ok ? "就绪 OK" : "失败"));
        }
        catch (Exception ex)
        {
            Console.WriteLine("启动异常: " + ex.Message);
        }
        finally
        {
            Console.WriteLine("测试结束，停止引擎...");
            eng.Stop();
            Console.WriteLine("引擎已停止");
        }
    }
}
