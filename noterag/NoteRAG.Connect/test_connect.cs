using System;
using System.Reflection;

class TestConnect
{
    static void Main()
    {
        string clsid = "B3C7A11E-4D2F-4B8A-9C5E-1F6A7B8C9D0E";
        try
        {
            Type t = Type.GetTypeFromCLSID(new Guid(clsid));
            if (t == null) { Console.WriteLine("GetTypeFromCLSID 返回 null"); return; }
            Console.WriteLine("类型: " + t.FullName + " assembly=" + t.Assembly.FullName);
            object obj = Activator.CreateInstance(t);
            Console.WriteLine("实例化成功: " + obj.GetType().FullName);
            object result = t.InvokeMember("GetCustomUI", BindingFlags.InvokeMethod, null, obj, new object[] { "Microsoft.OneNote" });
            Console.WriteLine("GetCustomUI 成功, 长度=" + result.ToString().Length);
        }
        catch (Exception ex)
        {
            Console.WriteLine("失败: " + ex.GetType().FullName);
            Console.WriteLine("消息: " + ex.Message);
            if (ex.InnerException != null)
                Console.WriteLine("内部: " + ex.InnerException.Message);
        }
    }
}
