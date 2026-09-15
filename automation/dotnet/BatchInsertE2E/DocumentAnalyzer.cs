using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Office.Interop.Word;

namespace BatchInsertE2E
{
    internal static class DocumentAnalyzer
    {
        public static string CaptureSemanticSnapshot(Document doc)
        {
            var snapshot = new StringBuilder();
            if (doc == null)
            {
                return "DOCUMENT|null";
            }

            AppendValue(snapshot, "DOCUMENT_TABLES", SafeValue(() => doc.Tables.Count));
            AppendValue(snapshot, "DOCUMENT_INLINE_SHAPES", SafeValue(() => doc.InlineShapes.Count));
            AppendValue(snapshot, "DOCUMENT_SHAPES", SafeValue(() => doc.Shapes.Count));

            for (var tableIndex = 1; tableIndex <= SafeInt(() => doc.Tables.Count); tableIndex++)
            {
                Table table = null;
                try
                {
                    table = doc.Tables[tableIndex];
                    AppendValue(snapshot, $"TABLE_{tableIndex}_ROWS", SafeValue(() => table.Rows.Count));
                    AppendValue(snapshot, $"TABLE_{tableIndex}_COLUMNS", SafeValue(() => table.Columns.Count));
                    AppendValue(snapshot, $"TABLE_{tableIndex}_AUTOFIT", SafeValue(() => table.AllowAutoFit));

                    for (var column = 1; column <= SafeInt(() => table.Columns.Count); column++)
                    {
                        try
                        {
                            var tableColumn = table.Columns[column];
                            AppendValue(snapshot, $"TABLE_{tableIndex}_COLUMN_{column}_WIDTH", SafeValue(() => tableColumn.Width));
                            AppendValue(snapshot, $"TABLE_{tableIndex}_COLUMN_{column}_PREFERRED_WIDTH", SafeValue(() => tableColumn.PreferredWidth));
                        }
                        catch (Exception ex)
                        {
                            AppendValue(snapshot, $"TABLE_{tableIndex}_COLUMN_{column}_ERROR", ex.GetType().FullName);
                        }
                    }

                    for (var row = 1; row <= SafeInt(() => table.Rows.Count); row++)
                    {
                        for (var column = 1; column <= SafeInt(() => table.Columns.Count); column++)
                        {
                            var prefix = $"TABLE_{tableIndex}_CELL_{row}_{column}";
                            try
                            {
                                var cell = table.Cell(row, column);
                                var range = cell.Range;
                                AppendValue(snapshot, prefix + "_TEXT", NormalizeCellText(range.Text));
                                AppendValue(snapshot, prefix + "_LIST_TYPE", SafeValue(() => range.ListFormat.ListType));
                                AppendValue(snapshot, prefix + "_LIST_VALUE", SafeValue(() => range.ListFormat.ListValue));
                                AppendValue(snapshot, prefix + "_INLINE_SHAPES", SafeValue(() => range.InlineShapes.Count));
                                AppendValue(snapshot, prefix + "_FIELDS", SafeValue(() => range.Fields.Count));
                                for (var fieldIndex = 1; fieldIndex <= SafeInt(() => range.Fields.Count); fieldIndex++)
                                {
                                    try
                                    {
                                        var field = range.Fields[fieldIndex];
                                        AppendValue(snapshot, prefix + $"_FIELD_{fieldIndex}_TYPE", SafeValue(() => field.Type));
                                        AppendValue(snapshot, prefix + $"_FIELD_{fieldIndex}_CODE", SafeValue(() => field.Code.Text));
                                        AppendValue(snapshot, prefix + $"_FIELD_{fieldIndex}_RESULT", SafeValue(() => field.Result.Text));
                                    }
                                    catch (Exception ex)
                                    {
                                        AppendValue(snapshot, prefix + $"_FIELD_{fieldIndex}_ERROR", ex.GetType().FullName);
                                    }
                                }
                            }
                            catch (Exception ex)
                            {
                                AppendValue(snapshot, prefix + "_ERROR", ex.GetType().FullName);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    AppendValue(snapshot, $"TABLE_{tableIndex}_ERROR", ex.GetType().FullName);
                }
            }

            return snapshot.ToString();
        }

        public static string ComputeSha256(string value)
        {
            using (var sha256 = SHA256.Create())
            {
                var bytes = Encoding.UTF8.GetBytes(value ?? string.Empty);
                var hash = sha256.ComputeHash(bytes);
                return BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
            }
        }

        public static void AddNumberingSentinel(Document doc, string imagePath)
        {
            if (doc == null || doc.Tables.Count == 0 || string.IsNullOrWhiteSpace(imagePath))
            {
                throw new ArgumentException("Preflight sentinel requires a table and an image.");
            }

            var cell = doc.Tables[1].Cell(1, 1);
            var range = cell.Range;
            range.SetRange(range.Start, range.End - 1);
            range.Text = "PREFLIGHT 999 sentinel";

            range = cell.Range;
            range.SetRange(range.Start, range.End - 1);
            range.Collapse(WdCollapseDirection.wdCollapseStart);
            range.InlineShapes.AddPicture(imagePath, false, true, range);

            range = cell.Range;
            range.SetRange(range.Start, range.End - 1);
            object outlineNumbered = false;
            object templateName = "WordToolsPreflight_" + Guid.NewGuid().ToString("N");
            var template = doc.ListTemplates.Add(ref outlineNumbered, ref templateName);
            var level = template.ListLevels[1];
            level.NumberStyle = WdListNumberStyle.wdListNumberStyleArabic;
            level.NumberFormat = "%1.";
            level.StartAt = 999;
            level.TrailingCharacter = WdTrailingCharacter.wdTrailingSpace;
            object continuePrevious = false;
            object applyTo = WdListApplyTo.wdListApplyToSelection;
            object defaultListBehavior = WdDefaultListBehavior.wdWord10ListBehavior;
            object applyLevel = 1;
            range.ListFormat.ApplyListTemplateWithLevel(
                template,
                ref continuePrevious,
                ref applyTo,
                ref defaultListBehavior,
                ref applyLevel);
        }

        private static int SafeInt(Func<int> getter)
        {
            try
            {
                return getter();
            }
            catch
            {
                return 0;
            }
        }

        private static object SafeValue<T>(Func<T> getter)
        {
            try
            {
                var value = getter();
                return value is IFormattable formattable
                    ? formattable.ToString(null, CultureInfo.InvariantCulture)
                    : value;
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.GetType().FullName;
            }
        }

        private static void AppendValue(StringBuilder builder, string key, object value)
        {
            builder.Append(key)
                .Append('=')
                .Append(value == null ? "<null>" : value.ToString().Replace("\\", "\\\\").Replace("\r", "\\r").Replace("\n", "\\n"))
                .Append('\n');
        }

        public static bool HasNumberedDescription(Document doc)
        {
            if (doc.Tables.Count == 0)
            {
                return false;
            }

            var table = doc.Tables[1];
            var numberedCount = 0;
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= 2; col++)
                {
                    try
                    {
                        var text = NormalizeCellText(table.Cell(row, col).Range.Text);
                        if (System.Text.RegularExpressions.Regex.IsMatch(text, @"^\d+\."))
                        {
                            numberedCount++;
                        }
                    }
                    catch
                    {
                    }
                }
            }

            return numberedCount >= 2;
        }

        public static bool HasSubfolderTitle(Document doc, string subfolderName)
        {
            if (doc.Tables.Count == 0)
            {
                return false;
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                try
                {
                    var text = NormalizeCellText(table.Cell(row, 1).Range.Text);
                    if (text.IndexOf(subfolderName, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return true;
                    }
                }
                catch
                {
                    // merged cells may throw on column 2; title row is merged across columns
                }
            }

            return false;
        }

        public static string GetLastImageRowCol2Text(Document doc)
        {
            if (doc.Tables.Count == 0 || doc.InlineShapes.Count == 0)
            {
                return string.Empty;
            }

            var table = doc.Tables[1];
            for (var row = table.Rows.Count; row >= 1; row--)
            {
                try
                {
                    var cell = table.Cell(row, 1).Range;
                    if (cell.InlineShapes.Count > 0)
                    {
                        return NormalizeCellText(table.Cell(row, 2).Range.Text);
                    }
                }
                catch
                {
                }
            }

            return string.Empty;
        }

        /// <summary>
        /// 返回最后一条图片行第 1..imagesPerRow 列的全部可见文本。
        /// 取代只读第 2 列的旧断言，使 N 列布局（含余数行的 N/A 范围）可被验证。
        /// </summary>
        public static string[] GetLastImageRowCellTexts(Document doc, int imagesPerRow)
        {
            if (doc.Tables.Count == 0 || doc.InlineShapes.Count == 0 || imagesPerRow < 1)
            {
                return new string[0];
            }

            var table = doc.Tables[1];
            for (var row = table.Rows.Count; row >= 1; row--)
            {
                try
                {
                    if (table.Cell(row, 1).Range.InlineShapes.Count == 0)
                    {
                        continue;
                    }

                    var texts = new string[imagesPerRow];
                    for (var col = 1; col <= imagesPerRow; col++)
                    {
                        texts[col - 1] = NormalizeCellText(table.Cell(row, col).Range.Text);
                    }

                    return texts;
                }
                catch
                {
                }
            }

            return new string[0];
        }

        public static string[] CollectDescriptionSamples(Document doc)        {
            var samples = new List<string>();
            if (doc.Tables.Count == 0)
            {
                return samples.ToArray();
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                var text = NormalizeCellText(table.Cell(row, 1).Range.Text);
                if (!string.IsNullOrWhiteSpace(text))
                {
                    samples.Add(text);
                }
            }

            return samples.ToArray();
        }

        public static bool HasNumberAfterDescription(Document doc)
        {
            return FindNumberedDescriptionCell(doc, text =>
                System.Text.RegularExpressions.Regex.IsMatch(text, @"-\d+$"));
        }

        public static bool HasCenterAlignedNumberedDescription(Document doc)
        {
            if (doc.Tables.Count == 0)
            {
                return false;
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= 2; col++)
                {
                    try
                    {
                        var cell = table.Cell(row, col);
                        var text = NormalizeCellText(cell.Range.Text);
                        if (!System.Text.RegularExpressions.Regex.IsMatch(text, @"\d"))
                        {
                            continue;
                        }

                        var alignment = cell.Range.ParagraphFormat.Alignment;
                        if (alignment == WdParagraphAlignment.wdAlignParagraphCenter)
                        {
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }
            }

            return false;
        }

        public static bool HasFolderNameDescription(Document doc)
        {
            if (doc.Tables.Count == 0)
            {
                return false;
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= 2; col++)
                {
                    try
                    {
                        var text = NormalizeCellText(table.Cell(row, col).Range.Text);
                        if (string.IsNullOrWhiteSpace(text))
                        {
                            continue;
                        }

                        if (text.IndexOf("sub-a", StringComparison.OrdinalIgnoreCase) >= 0
                            && text.IndexOf(".jpg", StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }
            }

            return false;
        }

        public static bool HasManualDescriptionRows(Document doc)
        {
            if (doc.Tables.Count == 0)
            {
                return false;
            }

            var table = doc.Tables[1];
            var manualRows = 0;
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                try
                {
                    var imageCell = table.Cell(row, 1).Range;
                    if (imageCell.InlineShapes.Count > 0)
                    {
                        continue;
                    }

                    var text = NormalizeCellText(table.Cell(row, 1).Range.Text);
                    if (string.IsNullOrWhiteSpace(text))
                    {
                        manualRows++;
                    }
                }
                catch
                {
                }
            }

            return manualRows >= 2;
        }

        private static bool FindNumberedDescriptionCell(Document doc, Func<string, bool> predicate)
        {
            if (doc.Tables.Count == 0)
            {
                return false;
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= 2; col++)
                {
                    try
                    {
                        var text = NormalizeCellText(table.Cell(row, col).Range.Text);
                        if (predicate(text))
                        {
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }
            }

            return false;
        }

        private static string NormalizeCellText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            return text.Replace("\r", string.Empty)
                .Replace("\n", string.Empty)
                .Replace("\a", string.Empty)
                .Replace("\x01", string.Empty)
                .Trim();
        }
    }
}
