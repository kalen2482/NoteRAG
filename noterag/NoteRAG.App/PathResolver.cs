using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;

namespace NoteRAG.App
{
    /// <summary>
    /// 路径失效检测 / 自动纠正 / 一次性迁移（BUG-01、Q-07）。
    /// 策略见增量架构设计 §2.6：优先探测程序所在目录及其上溯目录、已知新工程目录。
    /// </summary>
    public static class PathResolver
    {
        public const string OldRoot = "D:\\20260922-15-40-16-543";

        // 引擎可执行文件在「安装根」下的相对位置，按优先级排列。
        //
        //   engine\NoteRAG-Engine.exe   —— 0.5.9 起的正式布局
        //     （面向用户的所有地方都不再出现 weknora：安装目录、进程名、库文件名全部品牌化）
        //   weknora\WeKnora-lite.exe    —— 0.5.8 及更早的安装布局
        //   weknora\NoteRAG-Engine.exe  —— 过渡形态（目录还是旧的、文件已换名）
        //
        // 为什么要一次列三个：这三种形态在现实里都会碰到 ——
        //   · 老用户覆盖安装：0.5.8 的 weknora\ 目录可能因文件被占用而没被搬走；
        //   · 开发机：工程树里引擎一直躺在 D:\NoteRAG\weknora\（那是上游源码目录，不改名）；
        //   · 干净机首装：只有新布局。
        // 全部列上，"找不到引擎就罢工"这类问题就不会因为布局判断失误而出现。
        private static readonly string[] EngineRels = new string[]
        {
            "engine\\NoteRAG-Engine.exe",
            "weknora\\NoteRAG-Engine.exe",
            "weknora\\WeKnora-lite.exe",
        };

        /// <summary>在给定根目录下按优先级找引擎，返回第一个存在的相对路径；都没有则返回 null。</summary>
        private static string FindEngineRel(string root)
        {
            for (int i = 0; i < EngineRels.Length; i++)
            {
                try
                {
                    if (File.Exists(Path.Combine(root, EngineRels[i]))) return EngineRels[i];
                }
                catch { }
            }
            return null;
        }

        private const string DataRel = "graph\\onenote_markdown";

        // 发现工程根：candidates = {exe 目录, 当前目录} 各自上溯 0~2 级，取第一个含引擎程序的根
        public static string DiscoverRoot()
        {
            List<string> candidates = new List<string>();
            try { candidates.Add(Path.GetDirectoryName(Application.ExecutablePath)); } catch { }
            candidates.Add(AppDomain.CurrentDomain.BaseDirectory);
            try { candidates.Add(Directory.GetCurrentDirectory()); } catch { }

            for (int i = 0; i < candidates.Count; i++)
            {
                string c = candidates[i];
                if (string.IsNullOrEmpty(c)) continue;
                for (int up = 0; up < 3; up++)
                {
                    string root = Up(c, up);
                    if (string.IsNullOrEmpty(root)) continue;
                    if (FindEngineRel(root) != null) return root;
                }
            }
            return null;
        }

        private static string Up(string dir, int levels)
        {
            string d = dir;
            for (int i = 0; i < levels; i++)
            {
                string p = Path.GetDirectoryName(d);
                if (string.IsNullOrEmpty(p)) return null;
                d = p;
            }
            return d;
        }

        // 若引擎路径失效则在发现的工程根下纠正；返回是否发生改动
        public static bool TryFixEnginePath(AppSettings s)
        {
            if (s == null) return false;
            if (!string.IsNullOrEmpty(s.EngineExePath) && File.Exists(s.EngineExePath)) return false;
            string root = DiscoverRoot();
            if (string.IsNullOrEmpty(root)) return false;
            string rel = FindEngineRel(root);
            if (rel == null) return false;
            string exe = Path.Combine(root, rel);
            if (s.EngineExePath != exe)
            {
                s.EngineExePath = exe;
                return true;
            }
            return false;
        }

        // 若数据目录失效则在发现的工程根下纠正；返回是否发生改动
        public static bool TryFixDataDir(AppSettings s)
        {
            if (s == null) return false;
            if (!string.IsNullOrEmpty(s.OneNoteDataDir) && Directory.Exists(s.OneNoteDataDir)) return false;
            string root = DiscoverRoot();
            if (string.IsNullOrEmpty(root)) return false;
            string dd = Path.Combine(root, DataRel);
            if (Directory.Exists(dd) && s.OneNoteDataDir != dd)
            {
                s.OneNoteDataDir = dd;
                return true;
            }
            return false;
        }

        // 旧前缀重写兜底：以 OldRoot 开头时替换前缀并保留尾部（存在性校验通过才改）
        private static bool RewriteOldPrefix(AppSettings s, string newRoot)
        {
            bool changed = false;
            if (!string.IsNullOrEmpty(s.EngineExePath) &&
                s.EngineExePath.StartsWith(OldRoot, StringComparison.OrdinalIgnoreCase))
            {
                string tail = s.EngineExePath.Substring(OldRoot.Length).TrimStart('\\', '/');
                string cand = Path.Combine(newRoot, tail);
                if (File.Exists(cand))
                {
                    s.EngineExePath = cand;
                    changed = true;
                }
            }
            if (!string.IsNullOrEmpty(s.OneNoteDataDir) &&
                s.OneNoteDataDir.StartsWith(OldRoot, StringComparison.OrdinalIgnoreCase))
            {
                string tail = s.OneNoteDataDir.Substring(OldRoot.Length).TrimStart('\\', '/');
                string cand = Path.Combine(newRoot, tail);
                if (Directory.Exists(cand))
                {
                    s.OneNoteDataDir = cand;
                    changed = true;
                }
            }
            return changed;
        }

        /// <summary>
        /// 一次性迁移：仅在 StateStore.MigrationVersion 落后时执行；成功后推进版本并落盘。
        /// 返回配置是否被修正（供调用方 Toast「已自动修正引擎路径」）。
        /// </summary>
        public static bool MigrateOnce(AppSettings s, StateStore st)
        {
            if (s == null) return false;
            if (st != null && st.MigrationVersion >= StateStore.CurrentMigrationVersion) return false;

            bool changed = false;

            // 步骤 2/4：发现工程根 → 旧前缀重写兜底
            string root = DiscoverRoot();
            if (!string.IsNullOrEmpty(root) && RewriteOldPrefix(s, root)) changed = true;

            // 步骤 1/3：路径失效纠正
            if (TryFixEnginePath(s)) changed = true;
            if (TryFixDataDir(s)) changed = true;

            // 仅当本次确实定位到了工程根，才把一次性迁移标记为「已完成」。
            // 否则（例如首装时引擎目录恰好缺失/未就位）保留标记，下次启动继续尝试 ——
            // 否则迁移会被"空跑"用掉，OneNoteDataDir 将永远得不到自动纠正
            // （EngineManager.Start 只会补引擎路径，不会补数据目录）。
            if (st != null && !string.IsNullOrEmpty(root))
            {
                st.MigrationVersion = StateStore.CurrentMigrationVersion;
                st.Save();
            }
            return changed;
        }
    }
}
