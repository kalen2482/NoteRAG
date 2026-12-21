using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace NoteRAG.App
{
    public sealed class AddinHealthReport
    {
        public bool Ok;
        public bool DesktopOneNoteFound;
        public string OneNotePath = "";
        public bool AddinRegistered;
        public bool DisabledByUserOrResiliency;
        public bool TypeLibWin64Ok;
        public int TypeLibLoadHr;
        public bool ComLiveOk = true;
        public bool CpuAvx2Supported;
        public string Summary = "";
        public List<string> Issues = new List<string>();
    }

    /// <summary>
    /// OneNote 加载项与运行环境健康自检 & 一键修复：
    /// 识别仅装 UWP 商店版、Office 后台更新重置 LoadBehavior / Resiliency 禁用、
    /// 真实 LoadRegTypeLib 类型库加载异常以及 OneNote 运行中 COM 接口连通性异常。
    /// </summary>
    public static class OneNoteAddinHealth
    {
        private const string ProgId = "NoteRAG.Connect";
        private const string TypeLibGuid = "{0EA692EE-BB50-4E3C-AEF0-356D91732725}";

        [DllImport("oleaut32.dll", PreserveSig = true)]
        private static extern int LoadRegTypeLib(ref Guid rguid, ushort wVerMajor, ushort wVerMinor, uint lcid, out IntPtr pptlib);

        internal static Func<int> TypeLibLoadProbeOverride = null;
        internal static Func<string> LiveComProbeOverride = null;

        public static AddinHealthReport Check()
        {
            AddinHealthReport rep = new AddinHealthReport();
            rep.CpuAvx2Supported = LocalEmbeddingSetup.IsCpuAvx2Supported();

            // 1. 检测桌面版 ONENOTE.EXE（排除仅安装 UWP 商店版的情况）
            rep.OneNotePath = FindDesktopOneNoteExe();
            rep.DesktopOneNoteFound = !string.IsNullOrEmpty(rep.OneNotePath);
            if (!rep.DesktopOneNoteFound)
                rep.Issues.Add("未检测到 Microsoft OneNote 桌面版（仅支持 Office 桌面版，不支持商店版 UWP）");

            // 2. 检测 HKLM 加载项注册（按 OneNote 实际位数精确校验：x86 查 HKLM32，x64 查 HKLM64）
            rep.AddinRegistered = HasHklmAddinLoadBehavior3(rep.OneNotePath);
            if (!rep.AddinRegistered)
            {
                string arch = DetectPeArch(rep.OneNotePath);
                if (arch == "x86")
                    rep.Issues.Add("检测到 32 位 OneNote，但 32 位加载项注册表（HKLM32\\...\\Addins\\NoteRAG.Connect）缺失或被修改");
                else
                    rep.Issues.Add("OneNote 加载项未注册或 LoadBehavior 被修改");
            }

            // 3. 检测是否被 HKCU 覆盖为非 3 或被 Office Resiliency 列入禁用名单
            rep.DisabledByUserOrResiliency = IsDisabledInHkcu();
            if (rep.DisabledByUserOrResiliency)
                rep.Issues.Add("检测到 OneNote 将加载项列入了禁用/待恢复列表（常见于 Office 后台更新后）");

            // 4. 真实探测 COM 类型库是否可由系统加载（不仅看注册表键名，还要实际 LoadRegTypeLib）
            int typeLibHr;
            rep.TypeLibWin64Ok = CheckTypeLibUsable(out typeLibHr);
            rep.TypeLibLoadHr = typeLibHr;
            if (rep.DesktopOneNoteFound && !rep.TypeLibWin64Ok)
            {
                rep.Issues.Add(typeLibHr != 0
                    ? string.Format("OneNote COM 类型库加载失败 (HRESULT:0x{0:X8})", typeLibHr)
                    : "OneNote 64 位 COM 类型库 (TypeLib\\1.1\\0\\win64) 缺失或指向文件无效");
            }

            // 5. 若 OneNote 正在运行（或测试注入探测），实际调一次 COM GetHierarchy 验证端到端可用性
            if (LiveComProbeOverride != null)
            {
                string comErr = LiveComProbeOverride();
                rep.ComLiveOk = string.IsNullOrEmpty(comErr);
                if (!rep.ComLiveOk)
                    rep.Issues.Add("OneNote COM 实际调用失败：" + comErr);
            }
            else if (rep.DesktopOneNoteFound && OneNoteComService.IsOneNoteRunning())
            {
                string comErr;
                rep.ComLiveOk = OneNoteComService.ProbeComGetHierarchy(out comErr);
                if (!rep.ComLiveOk)
                    rep.Issues.Add("OneNote COM 实际调用失败：" + (string.IsNullOrEmpty(comErr) ? "未知错误" : comErr));
            }

            if (!rep.CpuAvx2Supported)
                rep.Issues.Add("当前 CPU 不支持 AVX2，建议在设置中使用云端 Embedding 或 Ollama");

            rep.Ok = rep.DesktopOneNoteFound && rep.AddinRegistered && !rep.DisabledByUserOrResiliency && rep.TypeLibWin64Ok && rep.ComLiveOk;
            if (rep.Ok)
                rep.Summary = "✓ 桌面版 OneNote、加载项与 COM 接口实测全部正常";
            else
                rep.Summary = "发现 " + rep.Issues.Count + " 项环境异常：" + string.Join("；", rep.Issues.ToArray());
            return rep;
        }

        /// <summary>一键自愈：清理 HKCU 禁用/覆盖记录，若 HKLM TypeLib 缺失则提权补齐。</summary>
        public static bool TryRepair(out string message)
        {
            List<string> done = new List<string>();
            try
            {
                // 用户态清理（无需 UAC）
                SafeDeleteHkcuSubkey(@"Software\Microsoft\Office\OneNote\Addins\" + ProgId);
                SafeDeleteHkcuSubkey(@"Software\Microsoft\Office\16.0\OneNote\Resiliency\DisabledItems");
                SafeDeleteHkcuSubkey(@"Software\Microsoft\Office\16.0\OneNote\Resiliency\CrashingAddinList");
                SafeDeleteHkcuSubkey(@"Software\Microsoft\Office\15.0\OneNote\Resiliency\DisabledItems");
                SafeDeleteHkcuSubkey(@"Software\Microsoft\Office\15.0\OneNote\Resiliency\CrashingAddinList");
                done.Add("已重置 OneNote 加载项禁用记录");

                string detectedExe = FindDesktopOneNoteExe();
                bool needRegAddin = !HasHklmAddinLoadBehavior3(detectedExe);
                bool needTypeLibWin64 = !CheckTypeLibWin64();
                string win32Path = "";
                if (needTypeLibWin64)
                {
                    win32Path = ReadTypeLibValue(RegistryView.Registry64, "Win32");
                    if (string.IsNullOrEmpty(win32Path)) win32Path = ReadTypeLibValue(RegistryView.Registry32, "Win32");
                    if (string.IsNullOrEmpty(win32Path)) needTypeLibWin64 = false;
                }

                if (needRegAddin || needTypeLibWin64)
                {
                    List<string> cmds = new List<string>();
                    if (needRegAddin)
                    {
                        string addin64 = @"HKLM\SOFTWARE\Microsoft\Office\OneNote\Addins\" + ProgId;
                        cmds.Add("reg add \"" + addin64 + "\" /v LoadBehavior /t REG_DWORD /d 3 /f /reg:64");
                        cmds.Add("reg add \"" + addin64 + "\" /v FriendlyName /t REG_SZ /d \"NoteRAG\" /f /reg:64");
                        cmds.Add("reg add \"" + addin64 + "\" /v Description /t REG_SZ /d \"NoteRAG - OneNote 个人 RAG 知识库插件\" /f /reg:64");
                        cmds.Add("reg add \"" + addin64 + "\" /v LoadBehavior /t REG_DWORD /d 3 /f /reg:32");
                        cmds.Add("reg add \"" + addin64 + "\" /v FriendlyName /t REG_SZ /d \"NoteRAG\" /f /reg:32");
                        cmds.Add("reg add \"" + addin64 + "\" /v Description /t REG_SZ /d \"NoteRAG - OneNote 个人 RAG 知识库插件\" /f /reg:32");
                        done.Add("已补齐 64/32 位 OneNote 加载项注册项");
                    }
                    if (needTypeLibWin64)
                    {
                        string regKey = @"HKLM\SOFTWARE\Classes\TypeLib\" + TypeLibGuid + @"\1.1\0\win64";
                        cmds.Add("reg add \"" + regKey + "\" /ve /t REG_SZ /d \"" + win32Path + "\" /f /reg:64");
                        done.Add("已补齐 64 位 OneNote TypeLib 注册项");
                    }

                    ProcessStartInfo psi = new ProcessStartInfo("cmd.exe", "/c " + string.Join(" & ", cmds.ToArray()));
                    psi.Verb = "runas";
                    psi.UseShellExecute = true;
                    psi.WindowStyle = ProcessWindowStyle.Hidden;
                    using (Process p = Process.Start(psi))
                    {
                        if (p != null) p.WaitForExit(12000);
                    }
                }

                AddinHealthReport after = Check();
                message = after.Ok
                    ? "✓ 修复成功（" + string.Join("，", done.ToArray()) + "），重启 OneNote 即可生效"
                    : "已执行修复（" + string.Join("，", done.ToArray()) + "），剩余项：" + after.Summary;
                return after.Ok;
            }
            catch (Exception ex)
            {
                message = "修复未完成：" + ex.Message;
                return false;
            }
        }

        public static string FindDesktopOneNoteExe()
        {
            string[] candidates = new string[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft Office\root\Office16\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft Office\root\Office16\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft Office\Office16\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft Office\Office16\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft Office\Office15\ONENOTE.EXE"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft Office\Office15\ONENOTE.EXE")
            };
            for (int i = 0; i < candidates.Length; i++)
                if (!string.IsNullOrEmpty(candidates[i]) && File.Exists(candidates[i])) return candidates[i];

            foreach (RegistryView view in new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (RegistryKey k = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\ONENOTE.EXE"))
                    {
                        if (k != null)
                        {
                            string p = Convert.ToString(k.GetValue("") ?? "").Trim('"');
                            if (!string.IsNullOrEmpty(p) && File.Exists(p)) return p;
                        }
                    }
                }
                catch { }
            }
            return "";
        }

        internal static string DetectPeArch(string exePath)
        {
            if (string.IsNullOrEmpty(exePath) || !File.Exists(exePath)) return "unknown";
            try
            {
                using (FileStream fs = new FileStream(exePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (BinaryReader br = new BinaryReader(fs))
                {
                    if (fs.Length < 0x40 || br.ReadUInt16() != 0x5A4D) return "unknown";
                    fs.Seek(0x3C, SeekOrigin.Begin);
                    int peOffset = br.ReadInt32();
                    if (peOffset < 0 || peOffset + 6 > fs.Length) return "unknown";
                    fs.Seek(peOffset, SeekOrigin.Begin);
                    if (br.ReadUInt32() != 0x00004550) return "unknown";
                    ushort machine = br.ReadUInt16();
                    if (machine == 0x8664) return "x64";
                    if (machine == 0x014C) return "x86";
                    if (machine == 0xAA64) return "ARM64";
                    return "0x" + machine.ToString("X4");
                }
            }
            catch { return "unknown"; }
        }

        internal static bool MatchesRequiredAddinView(string oneNoteArch, bool hklm64HasLb3, bool hklm32HasLb3)
        {
            if (string.Equals(oneNoteArch, "x86", StringComparison.OrdinalIgnoreCase))
                return hklm32HasLb3;
            if (string.Equals(oneNoteArch, "x64", StringComparison.OrdinalIgnoreCase))
                return hklm64HasLb3;
            return hklm64HasLb3 || hklm32HasLb3;
        }

        private static bool HasViewAddinLoadBehavior3(RegistryView view)
        {
            try
            {
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (RegistryKey k = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\OneNote\Addins\" + ProgId))
                {
                    if (k != null)
                    {
                        object v = k.GetValue("LoadBehavior");
                        if (v != null && Convert.ToInt32(v) == 3) return true;
                    }
                }
            }
            catch { }
            return false;
        }

        private static bool HasHklmAddinLoadBehavior3(string oneNotePath)
        {
            bool has64 = HasViewAddinLoadBehavior3(RegistryView.Registry64);
            bool has32 = HasViewAddinLoadBehavior3(RegistryView.Registry32);
            return MatchesRequiredAddinView(DetectPeArch(oneNotePath), has64, has32);
        }

        private static bool IsDisabledInHkcu()
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\OneNote\Addins\" + ProgId))
                {
                    if (k != null)
                    {
                        object v = k.GetValue("LoadBehavior");
                        if (v != null && Convert.ToInt32(v) != 3) return true;
                    }
                }
            }
            catch { }

            string[] resPaths = new string[]
            {
                @"Software\Microsoft\Office\16.0\OneNote\Resiliency\DisabledItems",
                @"Software\Microsoft\Office\16.0\OneNote\Resiliency\CrashingAddinList"
            };
            for (int i = 0; i < resPaths.Length; i++)
            {
                try
                {
                    using (RegistryKey k = Registry.CurrentUser.OpenSubKey(resPaths[i]))
                    {
                        if (k != null && k.ValueCount > 0) return true;
                    }
                }
                catch { }
            }
            return false;
        }

        private static bool CheckTypeLibWin64()
        {
            int ignored;
            return CheckTypeLibUsable(out ignored);
        }

        internal static string StripTypeLibResourceSuffix(string rawPath)
        {
            string s = (rawPath ?? "").Trim().Trim('"').Trim();
            if (string.IsNullOrEmpty(s)) return "";
            int lastSlash = s.LastIndexOf('\\');
            if (lastSlash > 0 && lastSlash < s.Length - 1)
            {
                bool allDigits = true;
                for (int i = lastSlash + 1; i < s.Length; i++)
                {
                    if (s[i] < '0' || s[i] > '9') { allDigits = false; break; }
                }
                if (allDigits) s = s.Substring(0, lastSlash);
            }
            return s;
        }

        private static bool CheckTypeLibUsable(out int loadHr)
        {
            loadHr = 0;
            if (TypeLibLoadProbeOverride != null)
            {
                loadHr = TypeLibLoadProbeOverride();
                return loadHr == 0;
            }

            string win64 = ReadTypeLibValue(RegistryView.Registry64, "win64");
            string win32 = ReadTypeLibValue(RegistryView.Registry64, "Win32");
            if (string.IsNullOrEmpty(win32)) win32 = ReadTypeLibValue(RegistryView.Registry32, "Win32");

            bool regPathOk = !string.IsNullOrEmpty(win64) || (!Environment.Is64BitOperatingSystem && !string.IsNullOrEmpty(win32));
            if (!regPathOk) return false;

            string candidatePath = !string.IsNullOrEmpty(win64) ? win64 : win32;
            string cleanPath = StripTypeLibResourceSuffix(candidatePath);
            if (!string.IsNullOrEmpty(cleanPath) && !File.Exists(cleanPath))
                return false;

            Guid libGuid = new Guid(TypeLibGuid);
            IntPtr pTypeLib = IntPtr.Zero;
            int hr = LoadRegTypeLib(ref libGuid, 1, 1, 0, out pTypeLib);
            if (pTypeLib != IntPtr.Zero)
            {
                try { Marshal.Release(pTypeLib); } catch { }
            }
            loadHr = hr;
            return hr == 0;
        }

        private static string ReadTypeLibValue(RegistryView view, string archSubkey)
        {
            try
            {
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (RegistryKey k = baseKey.OpenSubKey(@"SOFTWARE\Classes\TypeLib\" + TypeLibGuid + @"\1.1\0\" + archSubkey))
                {
                    if (k != null) return Convert.ToString(k.GetValue("") ?? "").Trim();
                }
            }
            catch { }
            return "";
        }

        private static void SafeDeleteHkcuSubkey(string subKey)
        {
            try { Registry.CurrentUser.DeleteSubKeyTree(subKey, false); } catch { }
        }
    }
}
