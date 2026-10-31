using System;
using System.Diagnostics;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Range = Microsoft.Office.Interop.Word.Range;
using WordTools.Services.Tables;

namespace WordTools.Services.Numbering
{
    internal static class TableCellReplacementService
    {
        // Only confirmed plan targets may enter this writer; candidate inspection stays read-only.
        internal static bool PrepareCellForReplacement(
            Cell cell, TableCellSnapshot snapshot, bool allowNaPlaceholder, bool allowLegacyOverwrite, Action beforeMutation = null)
        {
            if (cell == null || snapshot == null) return false;
            if (snapshot.IsProtectedObject) return false;
            if (snapshot.IsPureNaPlaceholder)
                return allowNaPlaceholder && ClearNumberingContent(cell, beforeMutation);
            if (snapshot.HasImage || snapshot.Kind == TableCellContentKind.Field)
                return allowLegacyOverwrite && ClearNumberingContent(cell, beforeMutation);
            if (snapshot.Kind == TableCellContentKind.Text)
                return allowLegacyOverwrite && ClearNumberingContent(cell, beforeMutation);
            return snapshot.Kind == TableCellContentKind.Empty;
        }

        private static bool ClearNumberingContent(Cell cell, Action beforeMutation)
        {
            try
            {
                if (HasNumbering(cell))
                {
                    Range r = cell.Range;
                    r.SetRange(r.Start, r.End - 1);
                    for (int i = r.Fields.Count; i >= 1; i--)
                    {
                        try
                        {
                            var field = r.Fields[i];
                            if (field.Type == WdFieldType.wdFieldSequence)
                            {
                                beforeMutation?.Invoke();
                                field.Delete();
                            }
                        }
                        catch (Exception ex)
                        {
                            WordToolsLog.Warn($"删除 SEQ 域失败: {ex.Message}");
                        }
                    }
                    r = cell.Range;
                    r.SetRange(r.Start, r.End - 1);
                    beforeMutation?.Invoke();
                    r.Text = "";
                }
                return true;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[TableService] PrepareCellForReplacement error: {ex.Message}");
                return false;
            }
        }

        internal static bool HasNumbering(Cell cell)
        {
            try
            {
                foreach (Field f in cell.Range.Fields)
                {
                    if (f.Type == WdFieldType.wdFieldSequence) return true;
                }
                Range r = cell.Range;
                r.SetRange(r.Start, r.End - 1);
                string text = r.Text ?? "";
                text = text.Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                return Regex.IsMatch(text, @"^\d+\.");
            }
            catch (Exception ex) { WordToolsLog.Warn($"表格操作失败: {ex.Message}"); }
            return false;
        }
    }
}
