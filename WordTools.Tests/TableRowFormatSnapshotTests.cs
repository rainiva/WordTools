using Microsoft.Office.Interop.Word;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 行格式快照的取值往返。原先是 TableStructurePolicyTests 里的两个用例，
    /// 该文件在 2026-09-16 列数边界变更中随自动扩列策略一并删除，这两条与列策略无关，单独保留。
    /// </summary>
    public sealed class TableRowFormatSnapshotTests
    {
        [Fact]
        public void Row_format_snapshot_reports_not_captured_when_absent()
        {
            var snapshot = TableRowFormatSnapshot.NotCaptured();
            Assert.False(snapshot.Captured);
        }

        [Fact]
        public void Row_format_snapshot_round_trips_allowed_properties()
        {
            var snapshot = TableRowFormatSnapshot.Create(
                24f,
                WdRowHeightRule.wdRowHeightExactly,
                1f, 2f, 3f, 4f,
                WdParagraphAlignment.wdAlignParagraphCenter,
                16777215);

            Assert.True(snapshot.Captured);
            Assert.Equal(24f, snapshot.RowHeight);
            Assert.Equal(1f, snapshot.TopPadding);
            Assert.Equal(4f, snapshot.RightPadding);
            Assert.Equal(16777215, snapshot.ShadingColor);
        }
    }
}
