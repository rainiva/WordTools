using System;
using Microsoft.Office.Interop.Word;
using WordApplication = Microsoft.Office.Interop.Word.Application;

namespace WordTools.Services
{
    /// <summary>
    /// 插图窗体编号选项的纯逻辑状态机（便于单元测试）。
    /// </summary>
    public sealed class InsertPhotosNumberingUiState
    {
        public bool AutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }
        public int NumberPosition { get; set; } = 1;
        public int NumberAlignment { get; set; } = 2;

        public bool NativeNumberingEnabled => AutoNumbering;

        public bool NumberAlignmentEnabled => AutoNumbering;

        public bool NumberAfterDescEnabled => AutoNumbering && !UseNativeNumbering;

        public int EffectiveNumberPosition
        {
            get
            {
                if (AutoNumbering && UseNativeNumbering)
                {
                    return 1;
                }

                return NumberPosition == 2 ? 2 : 1;
            }
        }

        public void ApplyNativeNumberingConstraints()
        {
            if (AutoNumbering && UseNativeNumbering && NumberPosition == 2)
            {
                NumberPosition = 1;
            }
        }

        public void ApplyExistingNativeNumberingDefaults(
            bool hasExistingNativeNumbering,
            int existingAlignment)
        {
            if (!hasExistingNativeNumbering)
            {
                return;
            }

            NumberPosition = 1;
            NumberAlignment = existingAlignment >= 1 && existingAlignment <= 3
                ? existingAlignment
                : 1;
        }
    }

    internal static class InsertPhotosNumberingDefaultsReader
    {
        internal static bool TryReadFromCurrentTable(
            WordApplication application,
            out int numberAlignment)
        {
            numberAlignment = 1;
            if (application == null)
            {
                return false;
            }

            try
            {
                Selection selection = application.Selection;
                if (selection == null
                    || !(bool)selection.Information[WdInformation.wdWithInTable])
                {
                    return false;
                }

                Table table = selection.Tables[1];
                int startRow = selection.Cells[1].RowIndex;
                bool found = false;
                int nearestDistance = int.MaxValue;

                foreach (Cell cell in table.Range.Cells)
                {
                    Microsoft.Office.Interop.Word.Range range = cell.Range.Duplicate;
                    range.SetRange(range.Start, range.End - 1);
                    if (range.ListFormat.ListType == WdListType.wdListNoNumbering)
                    {
                        continue;
                    }

                    int distance = Math.Abs(cell.RowIndex - Math.Max(1, startRow));
                    if (distance >= nearestDistance)
                    {
                        continue;
                    }

                    WdParagraphAlignment alignment = range.ParagraphFormat.Alignment;
                    if ((int)alignment == (int)WdConstants.wdUndefined)
                    {
                        continue;
                    }

                    numberAlignment = alignment == WdParagraphAlignment.wdAlignParagraphLeft
                        ? 1
                        : 2;
                    found = true;
                    nearestDistance = distance;
                }

                return found;
            }
            catch
            {
                numberAlignment = 1;
                return false;
            }
        }
    }
}
