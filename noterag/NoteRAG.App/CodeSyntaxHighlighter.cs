using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace NoteRAG.App
{
    /// <summary>
    /// 轻量级多语言代码语法高亮器（零第三方依赖），输出 OneNote 原生兼容的内联 span 着色 HTML。
    /// 支持：Python / C# / Java / JS / TS / Go / SQL / Bash / PowerShell / JSON / YAML / HTML / XML / CSS。
    /// 配色参考 Notion Light 主题，在浅灰代码框底色上清晰柔和。
    /// </summary>
    public static class CodeSyntaxHighlighter
    {
        private const string ColorKeyword = "#7719AA";   // 紫红：关键字
        private const string ColorString  = "#0F7B6C";   // 翠绿：字符串
        private const string ColorComment = "#8A8A98";   // 柔灰：注释
        private const string ColorNumber  = "#0B6E99";   // 深蓝：数字/常量
        private const string ColorKey     = "#AD1A72";   // 玫红：JSON/YAML 键名、HTML 标签

        private static readonly Dictionary<string, HashSet<string>> Keywords = BuildKeywordMap();

        private static Dictionary<string, HashSet<string>> BuildKeywordMap()
        {
            Dictionary<string, HashSet<string>> map = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);

            HashSet<string> py = MakeSet("def,class,return,if,elif,else,for,while,in,not,and,or,import,from,as,try,except,finally,with,yield,lambda,pass,break,continue,True,False,None,async,await,raise,global,nonlocal,del,is");
            map["python"] = py; map["py"] = py;

            HashSet<string> cs = MakeSet("using,namespace,class,struct,interface,enum,public,private,protected,internal,static,readonly,const,void,int,long,double,float,bool,string,char,byte,var,new,return,if,else,switch,case,default,for,foreach,while,do,break,continue,try,catch,finally,throw,async,await,null,true,false,this,base,override,virtual,sealed,abstract,out,ref,in,get,set");
            map["csharp"] = cs; map["cs"] = cs; map["c#"] = cs;

            HashSet<string> js = MakeSet("function,const,let,var,return,if,else,for,while,do,switch,case,break,continue,try,catch,finally,throw,new,class,extends,super,import,export,from,default,async,await,typeof,instanceof,true,false,null,undefined,this,interface,type,enum,implements,private,public,readonly");
            map["javascript"] = js; map["js"] = js; map["typescript"] = js; map["ts"] = js;

            HashSet<string> java = MakeSet("package,import,public,private,protected,class,interface,extends,implements,static,final,void,int,long,double,float,boolean,char,new,return,if,else,for,while,switch,case,break,continue,try,catch,finally,throw,throws,null,true,false,this,super");
            map["java"] = java;

            HashSet<string> go = MakeSet("package,import,func,type,struct,interface,var,const,return,if,else,for,range,switch,case,default,break,continue,defer,go,chan,select,map,make,new,nil,true,false");
            map["go"] = go; map["golang"] = go;

            HashSet<string> sql = MakeSet("SELECT,FROM,WHERE,INSERT,INTO,VALUES,UPDATE,SET,DELETE,CREATE,TABLE,DROP,ALTER,INDEX,JOIN,LEFT,RIGHT,INNER,OUTER,ON,GROUP,BY,ORDER,ASC,DESC,LIMIT,OFFSET,AS,AND,OR,NOT,NULL,IS,IN,LIKE,BETWEEN,DISTINCT,COUNT,SUM,AVG,MAX,MIN,HAVING,UNION,ALL,CASE,WHEN,THEN,ELSE,END,PRIMARY,KEY,FOREIGN");
            map["sql"] = sql;

            HashSet<string> sh = MakeSet("if,then,else,elif,fi,for,do,done,while,case,esac,function,return,exit,echo,export,local,readonly,in,true,false,cd,ls,grep,awk,sed,curl,sudo,chmod,chown,rm,cp,mv,mkdir,cat,find,param,try,catch,finally,foreach,Write-Host,Get-Item,Set-Location");
            map["bash"] = sh; map["sh"] = sh; map["shell"] = sh; map["powershell"] = sh; map["ps1"] = sh;

            return map;
        }

        private static HashSet<string> MakeSet(string csv)
        {
            string[] parts = csv.Split(',');
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < parts.Length; i++) set.Add(parts[i].Trim());
            return set;
        }

        public static string HighlightToHtml(string code, string language)
        {
            if (string.IsNullOrEmpty(code)) return "";
            string lang = (language ?? "").Trim().ToLowerInvariant();
            string[] lines = code.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            StringBuilder sb = new StringBuilder(code.Length * 2);

            for (int i = 0; i < lines.Length; i++)
            {
                if (i > 0) sb.Append("<br/>");
                sb.Append(HighlightLine(lines[i], lang));
            }
            return sb.ToString();
        }

        private static string HighlightLine(string line, string lang)
        {
            if (string.IsNullOrEmpty(line)) return "&nbsp;";

            if (lang == "json") return HighlightJsonLine(line);
            if (lang == "yaml" || lang == "yml") return HighlightYamlLine(line);
            if (lang == "html" || lang == "xml") return HighlightMarkupLine(line);

            HashSet<string> kw = null;
            if (!string.IsNullOrEmpty(lang)) Keywords.TryGetValue(lang, out kw);
            bool hashComment = (lang == "python" || lang == "py" || lang == "bash" || lang == "sh" || lang == "shell" || lang == "powershell" || lang == "ps1" || lang == "yaml" || lang == "yml");
            bool dashComment = (lang == "sql");
            bool slashComment = !hashComment && !dashComment;

            StringBuilder sb = new StringBuilder(line.Length * 2);
            int i = 0;
            int n = line.Length;
            while (i < n)
            {
                char c = line[i];

                // 行注释
                if ((hashComment && c == '#') ||
                    (dashComment && c == '-' && i + 1 < n && line[i + 1] == '-') ||
                    (slashComment && c == '/' && i + 1 < n && line[i + 1] == '/'))
                {
                    sb.Append(Span(line.Substring(i), ColorComment, true));
                    break;
                }

                // 字符串字面量
                if (c == '"' || c == '\'')
                {
                    int start = i++;
                    while (i < n)
                    {
                        if (line[i] == '\\' && i + 1 < n) { i += 2; continue; }
                        if (line[i] == c) { i++; break; }
                        i++;
                    }
                    sb.Append(Span(line.Substring(start, i - start), ColorString, false));
                    continue;
                }

                // 数字
                if (char.IsDigit(c) && (i == 0 || !char.IsLetterOrDigit(line[i - 1]) && line[i - 1] != '_'))
                {
                    int start = i++;
                    while (i < n && (char.IsLetterOrDigit(line[i]) || line[i] == '.')) i++;
                    sb.Append(Span(line.Substring(start, i - start), ColorNumber, false));
                    continue;
                }

                // 标识符 / 关键字
                if (char.IsLetter(c) || c == '_')
                {
                    int start = i++;
                    while (i < n && (char.IsLetterOrDigit(line[i]) || line[i] == '_' || (lang == "powershell" && line[i] == '-'))) i++;
                    string word = line.Substring(start, i - start);
                    if (kw != null && kw.Contains(word))
                        sb.Append(Span(word, ColorKeyword, false));
                    else
                        sb.Append(EncodeKeepSpaces(word));
                    continue;
                }

                sb.Append(EncodeKeepSpaces(c.ToString()));
                i++;
            }
            return sb.ToString();
        }

        private static string HighlightJsonLine(string line)
        {
            Match m = Regex.Match(line, @"^(\s*)(""[^""]+"")(\s*:\s*)(.*)$");
            if (m.Success)
            {
                string val = m.Groups[4].Value;
                string styledVal = Regex.Replace(EncodeKeepSpaces(val),
                    @"&quot;([^&]*?)&quot;",
                    "<span style=\"color:" + ColorString + "\">&quot;$1&quot;</span>");
                styledVal = Regex.Replace(styledVal,
                    @"\b(true|false|null|-?\d+(?:\.\d+)?)\b",
                    "<span style=\"color:" + ColorNumber + "\">$1</span>");
                return EncodeKeepSpaces(m.Groups[1].Value) +
                       Span(m.Groups[2].Value, ColorKey, false) +
                       EncodeKeepSpaces(m.Groups[3].Value) +
                       styledVal;
            }
            return EncodeKeepSpaces(line);
        }

        private static string HighlightYamlLine(string line)
        {
            if (line.TrimStart().StartsWith("#"))
                return Span(line, ColorComment, true);
            Match m = Regex.Match(line, @"^(\s*-?\s*)([\w\-\.]+)(:\s*)(.*)$");
            if (m.Success)
            {
                return EncodeKeepSpaces(m.Groups[1].Value) +
                       Span(m.Groups[2].Value, ColorKey, false) +
                       EncodeKeepSpaces(m.Groups[3].Value) +
                       Span(m.Groups[4].Value, ColorString, false);
            }
            return EncodeKeepSpaces(line);
        }

        private static string HighlightMarkupLine(string line)
        {
            string encoded = EncodeKeepSpaces(line);
            return Regex.Replace(encoded, @"(&lt;/?[\w\-:]+|/?&gt;)", "<span style=\"color:" + ColorKey + "\">$1</span>");
        }

        private static string Span(string raw, string color, bool italic)
        {
            string style = "color:" + color + (italic ? ";font-style:italic" : "");
            return "<span style=\"" + style + "\">" + EncodeKeepSpaces(raw) + "</span>";
        }

        private static string EncodeKeepSpaces(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            return WebUtility.HtmlEncode(raw).Replace("  ", "&nbsp;&nbsp;").Replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;");
        }
    }
}
