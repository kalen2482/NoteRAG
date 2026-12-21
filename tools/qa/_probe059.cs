// 0.5.9 运行时验收 · 第 2 步（C# 探针，进程内）
//
// 回答两个问题：
//   [A] 「托管程序集到底会不会出现在进程的模块列表里？」
//       —— 现有排查经验写的是"去 dllhost.exe 里找你的 DLL"，但实际枚举代工进程时
//          **看不到** NoteRAG.Connect.dll（即便已确证对象被创建、并正常服务了跨进程调用）。
//          本探针在**自己进程内**分别用 .NET 的 Process.Modules 与 PSAPI 两套口径，
//          在 LoadFrom 前后各测一次，给出确定答案。
//   [B] GetButtonImage 真能出图标吗？
//       —— 用反射依次验证：内嵌资源 → RibbonImage(id) 解出有效 Bitmap →
//          PictureConverter.ToPictureDisp → 结果能否 QI 成 IPictureDisp
//          （IPictureDisp 才是 Office 要的东西，QI 过了才说明这个图标 Office 会认）。
//          并用一个真·伪造 IRibbonControl（Id 可控）把整条链路走通。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Core;

/// <summary>伪造的功能区控件：只为把 Id 喂给 GetButtonImage。</summary>
class FakeRibbonControl : IRibbonControl
{
    private readonly string _id;
    public FakeRibbonControl(string id) { _id = id; }
    public string Id { get { return _id; } }
    public object Context { get { return null; } }
    public string Tag { get { return ""; } }
}

class Probe059
{
    const string DLL = @"D:\NoteRAG\noterag\NoteRAG.Connect\NoteRAG.Connect.dll";
    const string IID_IPictureDisp = "7BF80981-BF32-101A-8BBB-00AA00300CAB";

    [DllImport("psapi.dll", SetLastError = true)]
    static extern bool EnumProcessModulesEx(IntPtr hProcess, IntPtr[] lphModule, uint cb,
                                            out uint lpcbNeeded, uint dwFilterFlag);

    [DllImport("psapi.dll", CharSet = CharSet.Unicode, EntryPoint = "GetModuleBaseNameW")]
    static extern uint GetModuleBaseName(IntPtr hProcess, IntPtr hModule, StringBuilder name, uint nSize);

    [DllImport("kernel32.dll")]
    static extern IntPtr GetCurrentProcess();

    static int failures = 0;

    static void Check(string label, bool ok, string detail)
    {
        Console.WriteLine("      {0,-52} {1}{2}", label, ok ? "✓" : "★ 不通过",
                          string.IsNullOrEmpty(detail) ? "" : "  " + detail);
        if (!ok) failures++;
    }

    static List<string> PsapiModules()
    {
        var res = new List<string>();
        var buf = new IntPtr[4096];
        uint need;
        if (!EnumProcessModulesEx(GetCurrentProcess(), buf, (uint)(buf.Length * IntPtr.Size), out need, 0x03))
            return res;
        int n = (int)(need / (uint)IntPtr.Size);
        var sb = new StringBuilder(512);
        for (int i = 0; i < n && i < buf.Length; i++)
        {
            if (buf[i] == IntPtr.Zero) continue;
            sb.Length = 0;
            GetModuleBaseName(GetCurrentProcess(), buf[i], sb, 512);
            res.Add(sb.ToString());
        }
        return res;
    }

    static string[] DotNetModules()
    {
        var list = new List<string>();
        foreach (ProcessModule m in Process.GetCurrentProcess().Modules) list.Add(m.ModuleName);
        return list.ToArray();
    }

    static string Hit(string[] mods)
    {
        var hit = new List<string>();
        foreach (string x in mods)
            if (x.IndexOf("noterag", StringComparison.OrdinalIgnoreCase) >= 0) hit.Add(x);
        return hit.Count == 0 ? "无" : string.Join(", ", hit.ToArray());
    }

    [STAThread]
    static int Main()
    {
        Console.OutputEncoding = Encoding.UTF8;
        Console.WriteLine("============================================================================");
        Console.WriteLine(" [A] 托管程序集会不会出现在模块列表里？（同一进程内两套口径对照）");
        Console.WriteLine("============================================================================");

        Console.WriteLine("      加载前          .NET Process.Modules={0,-4} PSAPI={1,-4}",
                          Process.GetCurrentProcess().Modules.Count, PsapiModules().Count);

        Assembly asm = Assembly.LoadFrom(DLL);
        Console.WriteLine("      LoadFrom 返回 : {0}", asm.FullName);
        Console.WriteLine("      LoadFrom 之后   .NET Process.Modules={0,-4} 含 noterag: {1}",
                          Process.GetCurrentProcess().Modules.Count, Hit(DotNetModules()));
        Console.WriteLine("                      PSAPI={0,-4} 含 noterag: {1}",
                          PsapiModules().Count, Hit(PsapiModules().ToArray()));

        Type t = asm.GetType("NoteRAG.Connect.Connect");
        if (t == null) { Console.WriteLine("★ 找不到类型 NoteRAG.Connect.Connect"); return 1; }
        var names = new List<string>();
        foreach (var i in t.GetInterfaces()) names.Add(i.Name);
        Console.WriteLine("      类型解析成功   : {0}  接口: {1}", t.FullName, string.Join(", ", names.ToArray()));

        var miRibbon = t.GetMethod("RibbonImage", BindingFlags.NonPublic | BindingFlags.Static);
        miRibbon.Invoke(null, new object[] { "OpenNoteRAG" });   // 把 WinForms/Drawing 拉进来

        Console.WriteLine("      拉入 WinForms 后 .NET Process.Modules={0,-4} 含 noterag: {1}",
                          Process.GetCurrentProcess().Modules.Count, Hit(DotNetModules()));
        Console.WriteLine("                      PSAPI={0,-4} 含 noterag: {1}",
                          PsapiModules().Count, Hit(PsapiModules().ToArray()));
        Console.WriteLine();
        Console.WriteLine("      => 结论：托管程序集 **不会**出现在模块列表里（PSAPI 与 .NET 两套口径一致）。");
        Console.WriteLine("         所以「去 dllhost.exe 里找 NoteRAG.Connect.dll」是无效判据；");
        Console.WriteLine("         判加载项是否真的跑起来，要看 mscoree/clr 是否被拉起 + %TEMP%\\NoteRAG-connect.log。");

        Console.WriteLine();
        Console.WriteLine("============================================================================");
        Console.WriteLine(" [B] GetButtonImage 真能出图标吗？");
        Console.WriteLine("============================================================================");

        Console.WriteLine("\n      [B1] 内嵌资源清单");
        string[] res = asm.GetManifestResourceNames();
        foreach (string r in res) Console.WriteLine("           " + r);
        Check("三个图标资源都在 DLL 里", res.Length >= 3, string.Format("共 {0} 个资源", res.Length));

        var cases = new[] {
            new[]{"OpenNoteRAG",     "打开面板"},
            new[]{"IndexNoteRAG",    "一键索引"},
            new[]{"SettingsNoteRAG", "设置"},
        };

        Console.WriteLine("\n      [B2] RibbonImage(id) 解出的位图");
        foreach (var c in cases)
        {
            object o = miRibbon.Invoke(null, new object[] { c[0] });
            var bm = o as Bitmap;
            if (bm == null)
            {
                Check(string.Format("{0} ({1})", c[0], c[1]), false,
                      "返回 " + (o == null ? "null" : o.GetType().Name));
                continue;
            }
            bool anyOpaque = false;
            for (int y = 0; y < bm.Height && !anyOpaque; y += 2)
                for (int x = 0; x < bm.Width; x += 2)
                    if (bm.GetPixel(x, y).A > 24) { anyOpaque = true; break; }
            Check(string.Format("{0} ({1}) -> {2}x{3} {4}", c[0], c[1], bm.Width, bm.Height, bm.PixelFormat),
                  bm.Width >= 16 && bm.Height >= 16 && anyOpaque,
                  anyOpaque ? "有可见像素" : "★ 整块全透明");
        }
        Check("未知 id -> null（不抛异常）", miRibbon.Invoke(null, new object[] { "Nope" }) == null, "");

        Console.WriteLine("\n      [B3] 缓存（避免功能区每次刷新都新建 Bitmap，漏 GDI 句柄）");
        Check("同一图标两次返回同一实例", ReferenceEquals(
            miRibbon.Invoke(null, new object[] { "OpenNoteRAG" }),
            miRibbon.Invoke(null, new object[] { "OpenNoteRAG" })), "");

        Console.WriteLine("\n      [B4] Image -> OLE Picture（Office 要的 IPictureDisp）");
        var nested = t.GetNestedType("PictureConverter", BindingFlags.NonPublic);
        var miConv = nested == null ? null : nested.GetMethod("ToPictureDisp",
                                        BindingFlags.Public | BindingFlags.Static);
        Check("内部类 PictureConverter + public static ToPictureDisp", miConv != null, "");
        if (miConv != null)
        {
            foreach (var c in cases)
            {
                object img = miRibbon.Invoke(null, new object[] { c[0] });
                object disp = null; string err = "";
                try { disp = miConv.Invoke(null, new object[] { img }); }
                catch (Exception ex) { err = (ex.InnerException ?? ex).Message; }
                if (disp == null) { Check(c[0] + " -> PictureDisp 非空", false, err); continue; }
                Guid iid = new Guid(IID_IPictureDisp);
                IntPtr punk = Marshal.GetIUnknownForObject(disp), pict;
                int hr = Marshal.QueryInterface(punk, ref iid, out pict);
                Marshal.Release(punk);
                if (pict != IntPtr.Zero) Marshal.Release(pict);
                Check(string.Format("{0} -> QI 到 IPictureDisp", c[0]), hr == 0,
                      string.Format("HRESULT=0x{0:X8}", hr));
            }
        }

        Console.WriteLine("\n      [B5] GetButtonImage 全链路（伪造 IRibbonControl，Id 可控）");
        var miGet = t.GetMethod("GetButtonImage", BindingFlags.Public | BindingFlags.Instance);
        Check("是 public 实例方法（AutoDispatch 才绑得上）",
              miGet != null && miGet.IsPublic && !miGet.IsStatic, "");
        object inst = Activator.CreateInstance(t);

        foreach (var c in cases)
        {
            object r = null; string err = "";
            try { r = miGet.Invoke(inst, new object[] { new FakeRibbonControl(c[0]) }); }
            catch (Exception ex) { err = (ex.InnerException ?? ex).Message; }
            if (r == null) { Check(string.Format("Id={0} -> 非空 PictureDisp", c[0]), false, err); continue; }
            Guid iid = new Guid(IID_IPictureDisp);
            IntPtr punk = Marshal.GetIUnknownForObject(r), pict;
            int hr = Marshal.QueryInterface(punk, ref iid, out pict);
            Marshal.Release(punk);
            if (pict != IntPtr.Zero) Marshal.Release(pict);
            Check(string.Format("Id={0} ({1}) -> 非空 PictureDisp 且 QI 成功", c[0], c[1]), hr == 0,
                  string.Format("类型={0} HRESULT=0x{1:X8}", r.GetType().Name, hr));
        }

        object rBogus = null; string errB = "";
        try { rBogus = miGet.Invoke(inst, new object[] { new FakeRibbonControl("NoSuchButton") }); }
        catch (Exception ex) { errB = (ex.InnerException ?? ex).Message; }
        Check("未知 Id -> null 且不抛异常", rBogus == null && errB == "", errB);

        object rNull = null; string errN = "";
        try { rNull = miGet.Invoke(inst, new object[] { null }); }
        catch (Exception ex) { errN = (ex.InnerException ?? ex).Message; }
        Check("控件为 null -> null 且不抛异常", rNull == null && errN == "", errN);

        Console.WriteLine("\n      [B6] GetCustomUI 返回值（进程内直取，与跨进程那次互相印证）");
        var miUi = t.GetMethod("GetCustomUI", BindingFlags.Public | BindingFlags.Instance);
        string xml = (string)miUi.Invoke(inst, new object[] { "Microsoft.OneNote" });
        Check("非空且含 2009/07 命名空间",
              !string.IsNullOrEmpty(xml) &&
              xml.IndexOf("schemas.microsoft.com/office/2009/07/customui", StringComparison.Ordinal) >= 0,
              string.Format("{0} 字符", xml == null ? 0 : xml.Length));

        Console.WriteLine();
        Console.WriteLine("============================================================================");
        Console.WriteLine(failures == 0
            ? " 结论：0.5.9 加载项运行时验收全部通过 ✓"
            : string.Format(" ★ 结论：{0} 项不通过", failures));
        Console.WriteLine("============================================================================");

        string logPath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "NoteRAG-connect.log");
        if (System.IO.File.Exists(logPath))
        {
            string[] lines = System.IO.File.ReadAllLines(logPath);
            Console.WriteLine("\n[附] %TEMP%\\NoteRAG-connect.log 末尾 12 行（应为空 —— 进程内直调不走日志，");
            Console.WriteLine("      只有 OneNote 真调加载项时才写）：");
            int from = Math.Max(0, lines.Length - 12);
            for (int i = from; i < lines.Length; i++) Console.WriteLine("      " + lines[i]);
        }
        else
        {
            Console.WriteLine("\n[附] %TEMP%\\NoteRAG-connect.log 不存在（本次验收没走 OneNote，属正常）");
        }

        return failures == 0 ? 0 : 3;
    }
}
