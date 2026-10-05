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

        public NativeNumberingWriteSession(Document document, int startNumber, Action beforeMutation = null)
        {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            _cursor = new NumberingSequenceCursor(startNumber);

            object outlineNumbered = false;
            object templateName = "WordToolsNative_" + Guid.NewGuid().ToString("N");
            var templates = document.ListTemplates;
            beforeMutation?.Invoke();
            _template = templates.Add(ref outlineNumbered, ref templateName);

            ListLevel level = _template.ListLevels[1];
            beforeMutation?.Invoke();
            level.NumberStyle = WdListNumberStyle.wdListNumberStyleArabic;
            beforeMutation?.Invoke();
            level.NumberFormat = "%1.";
            beforeMutation?.Invoke();
            level.StartAt = startNumber;
            beforeMutation?.Invoke();
            level.TrailingCharacter = WdTrailingCharacter.wdTrailingSpace;
        }

        public bool TryApply(
            Cell cell,
            WdParagraphAlignment alignment,
            out int expected,
            out string error,
            bool preservePlannedText = false,
            Action beforeMutation = null)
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
                WordRange range = cell.Range.Duplicate;
                if (!IsSameComObject(range.Document, _document))
                {
                    error = "编号会话不能跨文档";
                    return false;
                }

                range.SetRange(range.Start, range.End - 1);
                string text = preservePlannedText ? (range.Text ?? string.Empty)
                    : NumberingTextParser.PrepareCellTextForNativeNumbering(range.Text ?? string.Empty);

                if (!NumberingClearService.TryRemoveListNumberingFromCell(cell, out error, beforeMutation)) return false;
                for (int i = preservePlannedText ? 0 : range.Fields.Count; i >= 1; i--)
                {
                    var field = range.Fields[i];
                    if (field.Type == WdFieldType.wdFieldSequence)
                    {
                        beforeMutation?.Invoke();
                        field.Delete();
                    }
                }

                range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                beforeMutation?.Invoke();
                range.Text = text;
                range = cell.Range;
                range.SetRange(range.Start, range.End - 1);

                expected = _cursor.TakeNext();
                object continuePrevious = _hasApplied;
                object applyTo = WdListApplyTo.wdListApplyToSelection;
                object defaultListBehavior = WdDefaultListBehavior.wdWord10ListBehavior;
                object applyLevel = 1;
                var list = range.ListFormat;
                beforeMutation?.Invoke();
                list.ApplyListTemplateWithLevel(
                    _template,
                    ref continuePrevious,
                    ref applyTo,
                    ref defaultListBehavior,
                    ref applyLevel);
                var paragraphFormat = range.ParagraphFormat;
                beforeMutation?.Invoke();
                paragraphFormat.Alignment = alignment;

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
