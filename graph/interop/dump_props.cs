using System;
using System.Reflection;
using OfficeIMO.OneNote;
class DumpProps {
    static void Main() {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Type[] ts = { typeof(OneNoteOutline), typeof(OneNoteParagraph), typeof(OneNoteTextRun) };
        foreach (var t in ts) {
            Console.WriteLine("== " + t.Name + " ==");
            foreach (var p in t.GetProperties()) {
                try { Console.WriteLine("  " + p.Name + " : " + p.PropertyType.Name); } catch {}
            }
            Console.WriteLine();
        }
    }
}
