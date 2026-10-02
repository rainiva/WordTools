using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace BatchInsertUIE2E
{
    internal static class EntryPersistenceProbe
    {
        internal static void VerifyIfRequested(Application word, ref Document doc, Dictionary<string, object> payload)
        {
            if (Environment.GetEnvironmentVariable("WORDTOOLS_E2E_VERIFY_ENTRY_REOPEN") != "1") return;
            var path = Path.Combine(Path.GetTempPath(), "wordtools-entry-reopen-" + Guid.NewGuid().ToString("N") + ".docx");
            if (File.Exists(path)) throw new IOException("Existing acceptance document preserved.");
            Document reopened = null;
            try
            {
                var before = Capture(doc);
                doc.SaveAs2(path);
                doc.Close(false);
                Marshal.ReleaseComObject(doc);
                doc = null;
                reopened = word.Documents.Open(path, ReadOnly: true);
                var after = Capture(reopened);
                var equal = SimpleJson.Serialize(before) == SimpleJson.Serialize(after);
                payload["entry_saved_reopened"] = new Dictionary<string, object>
                {
                    ["pass"] = equal, ["readonly_reopened"] = reopened.ReadOnly,
                    ["before"] = before, ["after"] = after,
                };
                if (!equal) throw new InvalidOperationException("Entry document changed after saving and reopening.");
            }
            catch
            {
                payload["pass"] = false;
                throw;
            }
            finally
            {
                if (reopened != null) { reopened.Close(false); Marshal.ReleaseComObject(reopened); }
                var resolved = Path.GetFullPath(path);
                var tempRoot = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                if (!resolved.StartsWith(tempRoot, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected entry persistence cleanup path.");
                if (File.Exists(resolved)) File.Delete(resolved);
            }
        }

        private static Dictionary<string, object> Capture(Document doc)
        {
            var tables = new List<object>();
            foreach (Table table in doc.Tables)
            {
                var cells = new List<object>();
                foreach (Cell cell in table.Range.Cells)
                {
                    var range = cell.Range;
                    var shapes = new List<object>();
                    foreach (InlineShape shape in range.InlineShapes)
                    {
                        shapes.Add(new Dictionary<string, object>
                        {
                            ["width"] = shape.Width, ["height"] = shape.Height, ["type"] = (int)shape.Type,
                        });
                    }
                    var paragraphs = new List<object>();
                    foreach (Paragraph paragraph in range.Paragraphs)
                    {
                        var list = paragraph.Range.ListFormat;
                        paragraphs.Add(new Dictionary<string, object>
                        {
                            ["alignment"] = (int)paragraph.Alignment, ["list_type"] = (int)list.ListType,
                            ["list_value"] = list.ListType == WdListType.wdListNoNumbering ? (int?)null : list.ListValue,
                        });
                    }
                    var fields = new List<object>();
                    foreach (Field field in range.Fields) fields.Add(new Dictionary<string, object> { ["type"] = (int)field.Type, ["code"] = field.Code.Text, ["result"] = field.Result.Text });
                    cells.Add(new Dictionary<string, object>
                    {
                        ["row"] = cell.RowIndex, ["col"] = cell.ColumnIndex, ["width"] = cell.Width,
                        ["text"] = range.Text, ["shapes"] = shapes, ["paragraphs"] = paragraphs, ["fields"] = fields,
                    });
                }
                tables.Add(new Dictionary<string, object> { ["rows"] = table.Rows.Count, ["cells"] = cells });
            }
            return new Dictionary<string, object>
            {
                ["table_count"] = doc.Tables.Count, ["inline_shape_count"] = doc.InlineShapes.Count,
                ["floating_shape_count"] = doc.Shapes.Count, ["body_text"] = doc.Content.Text, ["tables"] = tables,
            };
        }
    }
}
