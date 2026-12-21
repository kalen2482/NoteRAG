using System;
using System.IO;
using System.Text;
using OfficeIMO.OneNote;

class ReadOne {
    static void DumpContent(OneNotePage page, int depth) {
        string ind = new string(' ', depth * 2);
        if (page.DirectContent == null) { Console.WriteLine(ind + "(DirectContent=null)"); return; }
        Console.WriteLine(ind + "DirectContent items: " + page.DirectContent.Count);
        foreach (var c in page.DirectContent) {
            Console.WriteLine(ind + "  <" + c.GetType().Name + ">");
            OneNoteParagraph p = c as OneNoteParagraph;
            if (p != null) {
                foreach (var r in p.Runs) {
                    string t = "";
                    try { t = r.Text; } catch { try { t = r.ToString(); } catch { } }
                    Console.WriteLine(ind + "    run: " + t);
                }
            }
        }
    }

    static int Main(string[] args) {
        Console.OutputEncoding = Encoding.UTF8;
        if (args.Length == 0) { Console.WriteLine("usage: read_one <path>"); return 1; }
        string path = Path.GetFullPath(args[0]);
        Console.WriteLine("filesize: " + new FileInfo(path).Length + " bytes");
        try {
            var section = OneNoteSectionReader.Read(path);
            Console.WriteLine("# Section: " + section.Name);
            Console.WriteLine("# Pages count: " + (section.Pages != null ? section.Pages.Count : 0));
            if (section.Pages != null)
                foreach (var page in section.Pages) {
                    Console.WriteLine("\n## Page: '" + page.Title + "'");
                    DumpContent(page, 1);
                }
            return 0;
        } catch (Exception e) {
            Console.WriteLine("ERROR: " + e.GetType().FullName);
            Console.WriteLine(e.Message);
            Exception ie = e.InnerException;
            while (ie != null) { Console.WriteLine("INNER: " + ie.GetType().Name + ": " + ie.Message); ie = ie.InnerException; }
            return 1;
        }
    }
}
