using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using WordRange = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Numbering
{
    internal sealed class NativeNumberingWriteSession
    {
        private readonly Document _document;
        private readonly ListTemplate _template;
        private readonly NumberingSequenceCursor _cursor;
        private bool _hasApplied;

        public NativeNumberingWriteSession(Document document, int startNumber)
        {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            _cursor = new NumberingSequenceCursor(startNumber);

            object outlineNumbered = false;
            object templateName = "WordToolsNative_" + Guid.NewGuid().ToString("N");
            _template = document.ListTemplates.Add(ref outlineNumbered, ref templateName);

            ListLevel level = _template.ListLevels[1];
            level.NumberStyle = WdListNumberStyle.wdListNumberStyleArabic;
            level.NumberFormat = "%1.";
            level.StartAt = startNumber;
            level.TrailingCharacter = WdTrailingCharacter.wdTrailingSpace;
        }

        public bool TryApply(
            Cell cell,
            WdParagraphAlignment alignment,
            out int expected,
            out string error)
        {
            expected = 0;
            error = null;
            if (cell == null)
            {
                error = "目标单元格为空";
                return false;
            }

            try
            {
                WordRange range = cell.Range;
                if (!IsSameComObject(range.Document, _document))
                {
                    error = "编号会话不能跨文档";
                    return false;
                }

                range.SetRange(range.Start, range.End - 1);
                string text = NumberingTextParser.PrepareCellTextForNativeNumbering(
                    range.Text ?? string.Empty);

                range.ListFormat.RemoveNumbers();
                for (int i = range.Fields.Count; i >= 1; i--)
                {
                    if (range.Fields[i].Type == WdFieldType.wdFieldSequence)
                    {
                        range.Fields[i].Delete();
                    }
                }

                range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                range.Text = text;
                range = cell.Range;
                range.SetRange(range.Start, range.End - 1);

                expected = _cursor.TakeNext();
                object continuePrevious = _hasApplied;
                object applyTo = WdListApplyTo.wdListApplyToSelection;
                object defaultListBehavior = WdDefaultListBehavior.wdWord10ListBehavior;
                object applyLevel = 1;
                range.ListFormat.ApplyListTemplateWithLevel(
                    _template,
                    ref continuePrevious,
                    ref applyTo,
                    ref defaultListBehavior,
                    ref applyLevel);
                range.ParagraphFormat.Alignment = alignment;

                int observed = range.ListFormat.ListValue;
                if (observed != expected)
                {
                    error = string.Format(
                        "原生编号校验失败：期望 {0}，实际 {1}",
                        expected,
                        observed);
                    return false;
                }

                _hasApplied = true;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private static bool IsSameComObject(object left, object right)
        {
            if (ReferenceEquals(left, right))
            {
                return true;
            }

            IntPtr leftUnknown = IntPtr.Zero;
            IntPtr rightUnknown = IntPtr.Zero;
            try
            {
                leftUnknown = Marshal.GetIUnknownForObject(left);
                rightUnknown = Marshal.GetIUnknownForObject(right);
                return leftUnknown == rightUnknown;
            }
            catch
            {
                return false;
            }
            finally
            {
                if (leftUnknown != IntPtr.Zero)
                {
                    Marshal.Release(leftUnknown);
                }

                if (rightUnknown != IntPtr.Zero)
                {
                    Marshal.Release(rightUnknown);
                }
            }
        }
    }
}
