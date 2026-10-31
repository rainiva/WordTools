using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
// 测试工程启用 ImplicitUsings 后 `Range` 与 System.Range 二义（主工程无此问题）；
// 显式固定为 Word 互操作类型，编译语义两侧一致。
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Numbering
{
    internal static class NumberingScanService
    {
        private static void SafeIgnore(Exception ex, string context)
        {
            WordToolsLog.Warn($"{context}: {ex.Message}");
        }

        /// <summary>
        /// 在描述行添加自动编号（使用纯文本编号方式）。
        /// 只负责识别图片行、描述行和起始序列，实际单元格写入委托给写服务。
        /// </summary>
        internal static void AddNumberingToDescriptionRows(
            Table tbl,
            Document doc,
            int startRow = 1,
            int alignment = 1,
            bool needAutoNumbering = false,
            Action<string> progressCallback = null)
        {
            if (tbl == null || doc == null || !needAutoNumbering) return;

            try
            {
                // 计算起始编号（延续已有编号）
                int startNumber = 1;
                if (startRow > 1)
                {
                    startNumber = CalculateNextSequenceNumber(tbl, startRow);
                }

                // 对齐方式转换
                WdParagraphAlignment wdAlignment;
                switch (alignment)
                {
                    case 2:
                        wdAlignment = WdParagraphAlignment.wdAlignParagraphCenter;
                        break;
                    case 3:
                        wdAlignment = WdParagraphAlignment.wdAlignParagraphRight;
                        break;
                    default:
                        wdAlignment = WdParagraphAlignment.wdAlignParagraphLeft;
                        break;
                }

                int colCount = tbl.Columns.Count;
                int totalRows = tbl.Rows.Count;
                int totalToProcess = totalRows - startRow + 1;

                // 第一遍：预扫描所有行的图片状态
                bool[] rowHasImages = new bool[totalRows + 1];
                int scanStart = Math.Max(1, startRow - 1);
                for (int rowIdx = scanStart; rowIdx <= totalRows; rowIdx++)
                {
                    try
                    {
                        if ((rowIdx - scanStart) % 100 == 0 && rowIdx > scanStart)
                        {
                            System.Windows.Forms.Application.DoEvents();
                        }

                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        string rowText = tbl.Rows[rowIdx].Range.Text;
                        if (rowText != null && rowText.IndexOf('\x01') >= 0)
                        {
                            rowHasImages[rowIdx] = true;
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // 第二遍：为图片后的描述行写入递增编号
                int currentNumber = startNumber;
                for (int rowIdx = startRow; rowIdx <= totalRows; rowIdx++)
                {
                    try
                    {
                        if ((rowIdx - startRow) % 50 == 0 && rowIdx > startRow)
                        {
                            if (progressCallback != null && totalToProcess > 0)
                            {
                                int percent = (rowIdx - startRow) * 100 / totalToProcess;
                                progressCallback($"正在编号... {percent}%");
                            }
                            System.Windows.Forms.Application.DoEvents();
                        }

                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        bool currentRowHasImages = rowHasImages[rowIdx];
                        bool prevHasImages = rowIdx > 1 && rowHasImages[rowIdx - 1];
                        if (!currentRowHasImages && prevHasImages)
                        {
                            for (int colIdx = 1; colIdx <= colCount; colIdx++)
                            {
                                try
                                {
                                    NumberingWriteService.TryInsertNumberText(
                                        tbl,
                                        rowIdx,
                                        colIdx,
                                        wdAlignment,
                                        currentNumber,
                                        false,
                                        1,
                                        out _);
                                }
                                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                                currentNumber++;
                            }
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                progressCallback?.Invoke("编号完成 100%");
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "编号写入失败");
            }
        }

        internal static int CalculateNextSequenceNumber(Table tbl, int startRow, int tableColCount = 0)
        {
            int next;
            string source, error;
            if (!TryCalculateNextSequenceNumber(tbl, startRow, tableColCount, out next, out source, out error))
                throw new InvalidOperationException(error);
            return next;
        }

        internal static bool TryCalculateNextSequenceNumber(Table table, int startRow, int columns,
            out int next, out string source, out string error, int precedingColumns = 0, bool readSameRow = false)
        {
            next = 1;
            source = "无可信前序照片编号，从 1 开始";
            error = null;
            try
            {
                if (columns == 0) columns = table.Columns.Count;
                var seen = new System.Collections.Generic.HashSet<string>();
                string found = null;
                Func<int, int, PhotoNumberingCandidate> read = (row, column) =>
                {
                    var candidate = ReadPhotoCandidate(table, row, column, columns, seen);
                    if (candidate.State == PhotoNumberingCandidateState.Eligible)
                        found = string.Format("第 {0} 行第 {1} 列照片描述编号 {2}", row, column, candidate.Number);
                    return candidate;
                };
                // Read original same-row captions before row insertion; never inspect content about to be displaced.
                if (readSameRow)
                    for (int column = precedingColumns; column >= 1; column--)
                    {
                        var candidate = read(startRow + 1, column);
                        if (!TemplateNumberingPolicy.TryResolveCandidate(candidate, startRow + 1, column, out next, out error)) return false;
                        if (candidate.State == PhotoNumberingCandidateState.Eligible) { source = found; return true; }
                    }
                if (!TemplateNumberingPolicy.TryResolveStartNumber(startRow, columns, read, out next, out error)) return false;
                if (found != null) source = found;
                return true;
            }
            catch (Exception ex) { error = "读取照片编号起点失败：" + ex.Message; return false; }
        }

        private static PhotoNumberingCandidate ReadPhotoCandidate(Table table, int row, int column, int columns,
            System.Collections.Generic.HashSet<string> seen)
        {
            try
            {
                var physicalCells = table.Rows[row].Cells;
                if (physicalCells.Count != columns)
                {
                    bool currentPhotos = false, priorPhotos = false;
                    foreach (Cell physical in physicalCells) currentPhotos |= HasPhoto(physical.Range);
                    if (currentPhotos || row <= 1) return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                    foreach (Cell physical in table.Rows[row - 1].Cells) priorPhotos |= HasPhoto(physical.Range);
                    if (priorPhotos && IsUnnumberedFullWidthTitle(table, row, columns))
                        return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                    // A merged title without preceding photographs is excluded without asking Word for nonexistent logical cells.
                    return new PhotoNumberingCandidate(priorPhotos ? PhotoNumberingCandidateState.Ambiguous : PhotoNumberingCandidateState.Excluded,
                        reason: priorPhotos ? "合并行无法证明是照片描述" : null);
                }
                var cell = table.Cell(row, column);
                Range range = cell.Range.Duplicate;
                string key = range.Start + ":" + range.End;
                if (!seen.Add(key)) return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                string text = (range.Text ?? throw new InvalidOperationException("单元格文字不可读"))
                    .Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                if (HasPhoto(range) || string.Equals(text, "N/A", StringComparison.OrdinalIgnoreCase) || row <= 1)
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                // No same-column photograph means a template label or unrelated text, never a caption number.
                if (table.Rows[row - 1].Cells.Count != columns)
                {
                    foreach (Cell physical in table.Rows[row - 1].Cells)
                        if (HasPhoto(physical.Range)) return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "前序图片行存在合并");
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                }
                if (!HasPhoto(table.Cell(row - 1, column).Range))
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                if (cell.RowIndex != row || cell.ColumnIndex != column || table.Rows[row].Cells.Count != columns)
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "描述行存在合并或列形不明");
                foreach (Cell rowCell in table.Rows[row].Cells)
                    if (HasPhoto(rowCell.Range)) return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                if (range.Bookmarks.Count != 0 || range.ContentControls.Count != 0 || range.Comments.Count != 0
                    || range.Revisions.Count != 0 || cell.Tables.Count != 0)
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "照片描述含受保护对象");
                range.SetRange(range.Start, range.End - 1);
                var list = range.ListFormat;
                if (range.Fields.Count != 0)
                {
                    // Legacy SEQ needs an explicit photo identifier; adjacency and a numeric result alone cannot prove ownership.
                    if (range.Fields.Count != 1) return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "照片描述含混合域");
                    foreach (Field field in range.Fields)
                    {
                        int value;
                        if (field.Type == WdFieldType.wdFieldSequence
                            && Regex.IsMatch(field.Code.Text ?? "", @"^\s*SEQ\s+(?:Photo|PhotoNumber|Figure|图)(?=\s|$)", RegexOptions.IgnoreCase)
                            && int.TryParse((field.Result.Text ?? "").Trim(), out value))
                            return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Eligible, value);
                    }
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "域的照片编号来源无法确认");
                }
                if (list.ListType == WdListType.wdListBullet || list.ListType == WdListType.wdListPictureBullet)
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                // A one-column numbered title immediately after a photograph is structurally identical to a caption.
                // Without an explicit photo SEQ identifier above, neither visible text nor native list format proves provenance.
                if (columns == 1 && (list.ListType != WdListType.wdListNoNumbering
                    || NumberingTextParser.TryParseLeadingNumber(text, out _)))
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "单列表格无法区分编号标题与照片描述");
                if (list.ListType != WdListType.wdListNoNumbering)
                {
                    if (list.ListType != WdListType.wdListSimpleNumbering && list.ListType != WdListType.wdListOutlineNumbering)
                        return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "不是明确的数字列表");
                    if (list.ListTemplate.ListLevels[list.ListLevelNumber].NumberStyle == WdListNumberStyle.wdListNumberStyleBullet)
                        return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Eligible, list.ListValue);
                }
                int number;
                if (NumberingTextParser.TryParseLeadingNumber(text, out number))
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Eligible, number);
                if (Regex.IsMatch(text, @"-\d+\s*$"))
                {
                    if (IsUnnumberedGroupDescription(table, row, columns, text))
                        return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
                    return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "后置数字无法区分型号与照片编号");
                }
                return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded);
            }
            catch (Exception ex) { return new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, reason: "照片角色读取失败：" + ex.Message); }
        }

        private static bool IsUnnumberedFullWidthTitle(Table table, int row, int columns)
        {
            string text;
            return TryReadUnnumberedFullWidthTitle(table, row, columns, row - 1, out text);
        }

        private static bool IsUnnumberedGroupDescription(Table table, int row, int columns, string text)
        {
            if (columns <= 1) return false;
            // Walk only contiguous photo/description pairs to the nearest full-width group heading.
            // An unrelated row, protected object or missing pairing cannot authorize skipping a suffix.
            for (int candidateRow = row - 2; candidateRow >= 1; candidateRow -= 2)
            {
                var cells = table.Rows[candidateRow].Cells;
                if (cells.Count == 1)
                {
                    string title;
                    if (!TryReadUnnumberedFullWidthTitle(table, candidateRow, columns, row - 1, out title)) return false;
                    if (string.Equals(text, BatchInsert.Planning.BatchInsertPlanner.CleanGroupTitle(title), StringComparison.Ordinal)) return true;
                    // 相对路径只改变组标题，说明仍是末级目录名；严格结构证据必须先成立。
                    string folderName;
                    return FolderInsertOptions.TryReadRelativeFolderName(title, out folderName)
                        && string.Equals(text, BatchInsert.Planning.BatchInsertPlanner.CleanGroupTitle(folderName), StringComparison.Ordinal);
                }
                if (cells.Count != columns || candidateRow <= 1
                    || table.Rows[candidateRow - 1].Cells.Count != columns) return false;
                bool pairedPhoto = false;
                foreach (Cell description in cells)
                {
                    Range descriptionRange = description.Range;
                    if (description.RowIndex != candidateRow || HasPhoto(descriptionRange)
                        || descriptionRange.Fields.Count != 0 || descriptionRange.Bookmarks.Count != 0
                        || descriptionRange.ContentControls.Count != 0 || descriptionRange.Comments.Count != 0
                        || descriptionRange.Revisions.Count != 0 || description.Tables.Count != 0) return false;
                    string descriptionText = (descriptionRange.Text ?? throw new InvalidOperationException("描述文字不可读"))
                        .Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                    Cell photo = table.Cell(candidateRow - 1, description.ColumnIndex);
                    if (photo.RowIndex != candidateRow - 1 || photo.ColumnIndex != description.ColumnIndex) return false;
                    bool sameColumnPhoto = HasPhoto(photo.Range);
                    pairedPhoto |= sameColumnPhoto;
                    if (!sameColumnPhoto && descriptionText.Length != 0
                        && !string.Equals(descriptionText, "N/A", StringComparison.OrdinalIgnoreCase)) return false;
                }
                if (!pairedPhoto) return false;
            }
            return false;
        }

        private static bool TryReadUnnumberedFullWidthTitle(Table table, int row, int columns, int referenceRow, out string text)
        {
            text = null;
            var cells = table.Rows[row].Cells;
            var preceding = table.Rows[referenceRow].Cells;
            if (columns <= 1 || cells.Count != 1 || preceding.Count != columns) return false;
            Cell cell = cells[1];
            if (cell.RowIndex != row || cell.ColumnIndex != 1) return false;
            double width = 0;
            foreach (Cell prior in preceding)
            {
                double priorWidth = prior.Width;
                if (prior.RowIndex != referenceRow || priorWidth <= 0 || double.IsNaN(priorWidth)
                    || double.IsInfinity(priorWidth) || priorWidth >= (int)WdConstants.wdUndefined) return false;
                width += priorWidth;
            }
            double titleWidth = cell.Width;
            if (titleWidth <= 0 || double.IsNaN(titleWidth) || double.IsInfinity(titleWidth)
                || Math.Abs(titleWidth - width) > 0.75) return false;

            Range range = cell.Range.Duplicate;
            text = (range.Text ?? throw new InvalidOperationException("标题文字不可读"))
                .Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
            if (text.Length == 0 || range.Fields.Count != 0 || range.Bookmarks.Count != 0
                || range.ContentControls.Count != 0 || range.Comments.Count != 0
                || range.Revisions.Count != 0 || cell.Tables.Count != 0 || HasPhoto(range)) return false;
            range.SetRange(range.Start, range.End - 1);
            // Folder headings span the complete photo grid and are centered without numbering.
            // This excludes only a proven non-numbered row; merged native/SEQ/numeric captions
            // still stop the scan. Model suffixes such as XP770-2 never become a photo number.
            return range.ListFormat.ListType == WdListType.wdListNoNumbering
                && range.ParagraphFormat.Alignment == WdParagraphAlignment.wdAlignParagraphCenter
                && !Regex.IsMatch(text, @"^\d+\.");
        }

        private static bool HasPhoto(Range range)
        {
            bool photo = false;
            // Inspect every object, even after finding a photograph. A mixed OLE/chart/textbox row is not a trusted photo row.
            foreach (InlineShape shape in range.InlineShapes)
            {
                var type = shape.Type;
                if (type != WdInlineShapeType.wdInlineShapePicture && type != WdInlineShapeType.wdInlineShapeLinkedPicture)
                    throw new InvalidOperationException("存在非照片内嵌对象，无法证明照片角色");
                photo = true;
            }
            foreach (Shape shape in range.Document.Shapes)
            {
                int anchor = shape.Anchor.Start;
                if (anchor < range.Start || anchor >= range.End) continue;
                var type = shape.Type;
                if (type != Microsoft.Office.Core.MsoShapeType.msoPicture && type != Microsoft.Office.Core.MsoShapeType.msoLinkedPicture)
                    throw new InvalidOperationException("存在非照片浮动对象，无法证明照片角色");
                photo = true;
            }
            if (photo && (range.Bookmarks.Count != 0 || range.ContentControls.Count != 0
                || range.Comments.Count != 0 || range.Revisions.Count != 0 || range.Fields.Count != 0
                || range.Tables.Count > 1))
                throw new InvalidOperationException("图片行包含受保护对象，无法证明照片角色");
            return photo;
        }

        // Keep traversal independent of COM so partial and merged rows can be regression tested.
        internal static int CalculateNextSequenceNumber(
            int startRow, int tableColCount, Func<int, int, int?> readNumber)
        {
            if (startRow <= 1)
            {
                return 1;
            }

            for (int row = startRow - 1; row >= 1; row--)
            {
                // A partial photo row leaves its right-hand description cells blank.
                // Reverse document order finds the last number without skipping those rows.
                for (int column = tableColCount; column >= 1; column--)
                {
                    try
                    {
                        int? value = readNumber(row, column);
                        if (value.HasValue)
                        {
                            return value.Value + 1;
                        }
                    }
                    catch (COMException)
                    {
                        // A merged or unavailable cell must not hide earlier cells in this row.
                    }
                }
            }

            return 1;
        }

        internal static int? ExtractNumberFromCell(Cell cell)
        {
            try
            {
                var signals = CollectFormatSignals(cell);
                var format = NumberingFormatClassifier.Classify(signals);

                if (format == NumberingFormat.Native)
                {
                    return ExtractNativeListValue(cell);
                }

                if (format == NumberingFormat.PlainText
                    && NumberingTextParser.TryParseLeadingNumber(signals.CellText, out int plainNumber))
                {
                    return plainNumber;
                }

                if (format == NumberingFormat.LegacySeq)
                {
                    return ExtractSeqFieldNumber(cell);
                }
            }
            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
            return null;
        }

        internal static NumberingFormatSignals CollectFormatSignals(Cell cell)
        {
            bool hasListFormat = false;
            bool hasSeqField = false;
            string cellText = string.Empty;

            try
            {
                Range range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                cellText = (range.Text ?? string.Empty)
                    .Replace("\r", string.Empty)
                    .Replace("\n", string.Empty)
                    .Replace("\a", string.Empty)
                    .Trim();
                hasListFormat = range.ListFormat.ListType != WdListType.wdListNoNumbering;
            }
            catch (Exception ex) { SafeIgnore(ex, "收集编号格式信号失败"); }

            try
            {
                foreach (Field field in cell.Range.Fields)
                {
                    if (field.Type == WdFieldType.wdFieldSequence)
                    {
                        hasSeqField = true;
                        break;
                    }
                }
            }
            catch (Exception ex) { SafeIgnore(ex, "收集 SEQ 域信号失败"); }

            return new NumberingFormatSignals(hasListFormat, hasSeqField, cellText);
        }

        private static int? ExtractNativeListValue(Cell cell)
        {
            try
            {
                Range range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                if (range.ListFormat.ListType == WdListType.wdListNoNumbering)
                {
                    return null;
                }

                return range.ListFormat.ListValue;
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "读取原生列表编号失败");
                return null;
            }
        }

        private static int? ExtractSeqFieldNumber(Cell cell)
        {
            foreach (Field field in cell.Range.Fields)
            {
                if (field.Type == WdFieldType.wdFieldSequence)
                {
                    string resultText = field.Result != null ? field.Result.Text : null;
                    if (!string.IsNullOrEmpty(resultText)
                        && NumberingTextParser.TryParseLeadingNumber(resultText.Trim(), out int seqNumber))
                    {
                        return seqNumber;
                    }
                }
            }

            return null;
        }

        internal static int? ExtractNumberFromCellText(string cellText)
        {
            if (NumberingTextParser.TryParseLeadingNumber(cellText, out int number))
            {
                return number;
            }

            return null;
        }
    }
}
