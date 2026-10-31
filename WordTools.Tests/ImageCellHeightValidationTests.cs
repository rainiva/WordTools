using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Images;
using Xunit;

namespace WordTools.Tests
{
    public sealed class ImageCellHeightValidationTests
    {
        [Theory]
        [InlineData(2.2f, WdRowHeightRule.wdRowHeightAuto, true)]
        [InlineData(2.2f, WdRowHeightRule.wdRowHeightAtLeast, true)]
        [InlineData(9.95f, WdRowHeightRule.wdRowHeightAtLeast, true)]
        [InlineData(2.2f, WdRowHeightRule.wdRowHeightExactly, false)]
        [InlineData(9.95f, WdRowHeightRule.wdRowHeightExactly, false)]
        [InlineData(10f, WdRowHeightRule.wdRowHeightExactly, true)]
        [InlineData(2.2f, (WdRowHeightRule)9999999, false)]
        public void Small_height_is_allowed_only_when_the_row_can_grow(
            float height, WdRowHeightRule rule, bool expected)
        {
            Validate(height, () => rule, expected);
        }

        [Fact]
        public void Unreadable_rule_keeps_the_small_height_guard()
        {
            Validate(2.2f, () => throw new COMException("HeightRule unavailable"), false);
        }

        private static void Validate(float height, Func<WdRowHeightRule> readRule, bool expected)
        {
            string file = Path.GetTempFileName();
            try
            {
                File.WriteAllBytes(file, new byte[] { 1 });
                int ruleReads = 0;
                int writes = 0;
                var cell = DispatchProxy.Create<Cell, TableSelectionReaderTests.ReadOnlyWordProxy>();
                ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)cell).Handler = (method, args) =>
                {
                    if (method.Name == "get_RowIndex" || method.Name == "get_ColumnIndex") return 1;
                    if (method.Name == "get_Height") return height;
                    if (method.Name == "get_Width") return 261.4f;
                    if (method.Name == "get_HeightRule") { ruleReads++; return readRule(); }
                    writes++;
                    throw new InvalidOperationException("Unexpected cell access: " + method.Name);
                };

                bool actual = new WordImageCellWriter().ValidateCellForImage(cell, file, out var error);
                Assert.Equal(expected, actual);
                Assert.Equal(height < 10f ? 1 : 0, ruleReads);
                Assert.Equal(0, writes);
                if (expected) Assert.Null(error);
                else Assert.False(string.IsNullOrEmpty(error));
            }
            finally { File.Delete(file); }
        }
    }
}
