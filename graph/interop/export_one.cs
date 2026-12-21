using System;
using System.IO;
using System.Text;
using OfficeIMO.OneNote;

class ExportOne {
    static void ExtractElement(object item, StringBuilder sb) {
        OneNoteParagraph p = item as OneNoteParagraph;
        if (p != null) {
            if (p.Runs != null)
                foreach (var r in p.Runs) {
                    OneNoteTextRun tr = r as OneNoteTextRun;
                    if (tr != null && tr.Text != null) sb.Append(tr.Text);
                }
            sb.AppendLine();
            if (p.Children != null) foreach (var c in p.Children) ExtractElement(c, sb);
            return;
        }
        OneNoteOutline o = item as OneNoteOutline;
        if (o != null) {
            if (o.Children != null) foreach (var c in o.Children) ExtractElement(c, sb);
            return;
        }
        OneNoteTable tbl = item as OneNoteTable;
        if (tbl != null && tbl.Rows != null && tbl.Rows.Count > 0) {
            sb.AppendLine();
            int maxCols = 0;
            var matrix = new System.Collections.Generic.List<System.Collections.Generic.List<string>>();
            foreach (var row in tbl.Rows) {
                var cells = new System.Collections.Generic.List<string>();
                if (row != null && row.Cells != null) {
                    foreach (var cell in row.Cells) {
                        var csb = new StringBuilder();
                        if (cell != null && cell.Content != null) {
                            foreach (var el in cell.Content) ExtractElement(el, csb);
                        }
                        string txt = csb.ToString().Replace("\r", " ").Replace("\n", " ").Replace("|", "\\|").Trim();
                        while (txt.Contains("  ")) txt = txt.Replace("  ", " ");
                        cells.Add(txt);
                    }
                }
                if (cells.Count > maxCols) maxCols = cells.Count;
                if (cells.Count > 0) matrix.Add(cells);
            }
            if (matrix.Count > 0 && maxCols > 0) {
                for (int r = 0; r < matrix.Count; r++) {
                    sb.Append("|");
                    for (int c = 0; c < maxCols; c++) {
                        sb.Append(" ").Append(c < matrix[r].Count ? matrix[r][c] : "").Append(" |");
                    }
                    sb.AppendLine();
                    if (r == 0) {
                        sb.Append("|");
                        for (int c = 0; c < maxCols; c++) sb.Append(" --- |");
                        sb.AppendLine();
                    }
                }
                sb.AppendLine();
            }
            return;
        }
    }

    static int Main(string[] args) {
        Console.OutputEncoding = Encoding.UTF8;
        if (args.Length == 0) { Console.WriteLine("usage: export_one <path.one>"); return 1; }
        string path = Path.GetFullPath(args[0]);
        try {
            var section = OneNoteSectionReader.Read(path);
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("---");
            sb.AppendLine("section: " + section.Name);
            sb.AppendLine("source: " + path);
            sb.AppendLine("---");
            sb.AppendLine();
            if (section.Pages != null)
                foreach (var page in section.Pages) {
                    sb.AppendLine("## " + page.Title);
                    sb.AppendLine();
                    if (page.Outlines != null)
                        foreach (var o in page.Outlines) ExtractElement(o, sb);
                    sb.AppendLine();
                }
            Console.Write(sb.ToString());
            return 0;
        } catch (Exception e) {
            Console.WriteLine("ERROR: " + e.GetType().FullName + ": " + e.Message);
            Exception ie = e.InnerException;
            while (ie != null) { Console.WriteLine("INNER: " + ie.GetType().Name + ": " + ie.Message); ie = ie.InnerException; }
            return 1;
        }
    }
}
