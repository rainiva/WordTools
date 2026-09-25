using System.Collections.Generic;
using WordTools.Services.Numbering;

namespace WordTools.Tests.Fixtures
{
    /// <summary>
    /// 编号刷新等价集的共享快照素材（V2 计划 Task 6）。
    ///
    /// 每个案例只携带纯输入（行/列快照 + columnCount），不引入新的快照模型；
    /// 案例编号与覆盖矩阵一一对应：纯文本编号、原生列表、SEQ 域、图片行、描述行、
    /// 孤立编号、合并单元格、缺列、从光标刷新、取消、COM 读取失败。
    /// </summary>
    internal sealed class NumberingRefreshCase
    {
        public NumberingRefreshCase(string id, List<NumberingRefreshRowSnapshot> rows, int columnCount)
        {
            Id = id;
            Rows = rows;
            ColumnCount = columnCount;
        }

        public string Id { get; }

        public List<NumberingRefreshRowSnapshot> Rows { get; }

        public int ColumnCount { get; }
    }

    internal static class NumberingRefreshCases
    {
        /// <summary>纯文本编号：整表没有任何图片行，planner 不认领（旧 regex 路径的地盘）。</summary>
        internal static NumberingRefreshCase PlainTextWithoutImages()
        {
            return new NumberingRefreshCase(
                "EQ-TEXT-ONLY",
                new List<NumberingRefreshRowSnapshot>
                {
                    DescriptionRow(1, "1. 01", "2. 02"),
                    DescriptionRow(2, "3. 03", "9. 04"),
                },
                columnCount: 2);
        }

        /// <summary>描述行全部缺号：图片在 1、2 列，描述格为空 → 两格都补写。</summary>
        internal static NumberingRefreshCase ImageRowWithEmptyDescriptions()
        {
            return new NumberingRefreshCase(
                "EQ-MISSING",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    DescriptionRow(2, null, null),
                },
                columnCount: 2);
        }

        /// <summary>当前值已连续正确：非原生路径下应投影为 Skip（不落笔）。</summary>
        internal static NumberingRefreshCase AlreadyCorrectTextNumbers()
        {
            return new NumberingRefreshCase(
                "EQ-CORRECT",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    DescriptionRow(2, "1. 01", "2. 02"),
                },
                columnCount: 2);
        }

        /// <summary>
        /// 原生列表 / SEQ 域混排：只要计划含任一原生格，全部参与格都经原生会话逐格写入
        /// （真 Word 取证：文本格也会被转换为原生列表，见 AC-EQ-NATIVE），
        /// 正确值也不得 Skip。
        /// </summary>
        internal static NumberingRefreshCase NativeAndTextMixed()
        {
            return new NumberingRefreshCase(
                "EQ-NATIVE",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    DescriptionRowNative(2, new[] { 1 }, "1. 01", "2. 02"),
                },
                columnCount: 2);
        }

        /// <summary>
        /// 孤立编号 / 合并单元格读不到图片列：第 2 列无配对图片却带编号 → Clear，
        /// 且整表标记 HasStrayNumbering（调用方据此回退旧路径）。
        /// </summary>
        internal static NumberingRefreshCase StrayNumberingCell()
        {
            return new NumberingRefreshCase(
                "EQ-STRAY",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1),
                    DescriptionRow(2, "1. 01", "2. 02"),
                },
                columnCount: 2);
        }

        /// <summary>
        /// 合并单元格 / 缺列（描述侧不可读）：图片在 1、2 列，描述行第 2 列读不到。
        /// 运行期写入必然抛 COM 异常 → 投影为 Failure，编号仍参与计数。
        /// </summary>
        internal static NumberingRefreshCase UnreadableDescriptionCell()
        {
            var description = new NumberingRefreshRowSnapshot(2, new List<NumberingRefreshCellSnapshot>
            {
                new NumberingRefreshCellSnapshot(1, hasImage: false, leadingNumber: 1, nativeNumbering: false),
            });

            return new NumberingRefreshCase(
                "EQ-UNREADABLE",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    description,
                },
                columnCount: 2);
        }

        /// <summary>相邻图片行（无描述行可配对）：只有最后一组产生操作，序号从 1 起算。</summary>
        internal static NumberingRefreshCase AdjacentImageRows()
        {
            return new NumberingRefreshCase(
                "EQ-ADJACENT",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    ImageRow(2, 1, 2),
                    DescriptionRow(3, "1. 01", "5. 02"),
                },
                columnCount: 2);
        }

        /// <summary>
        /// 从光标刷新：planner 是纯函数、不感知光标，光标之前的行同样进入操作序列；
        /// 跳过哪些行由调用方按 scanStart 过滤（等价集锁定该分工）。
        /// </summary>
        internal static NumberingRefreshCase RefreshFromCursorRowsBeforeCursorIncluded()
        {
            return new NumberingRefreshCase(
                "EQ-CURSOR",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    DescriptionRow(2, "1. 01", "2. 02"),
                    ImageRow(3, 1, 2),
                    DescriptionRow(4, "7. 03", "4. 04"),
                },
                columnCount: 2);
        }

        /// <summary>
        /// COM 读取失败：快照集合中的 null 行被忽略；配对严格要求 rowIndex+1，
        /// 因此第 3 行不会与第 1 行图片配对，整表无操作（绝不猜测跨行配对）。
        /// </summary>
        internal static NumberingRefreshCase RowMissingFromSnapshot()
        {
            return new NumberingRefreshCase(
                "EQ-COM-FAIL",
                new List<NumberingRefreshRowSnapshot>
                {
                    ImageRow(1, 1, 2),
                    null,
                    DescriptionRow(3, "1. 01", "2. 02"),
                },
                columnCount: 2);
        }

        internal static NumberingRefreshRowSnapshot ImageRow(int rowIndex, params int[] imageColumns)
        {
            var cells = new List<NumberingRefreshCellSnapshot>();
            foreach (var column in imageColumns)
            {
                cells.Add(new NumberingRefreshCellSnapshot(column, hasImage: true, leadingNumber: null, nativeNumbering: false));
            }

            return new NumberingRefreshRowSnapshot(rowIndex, cells);
        }

        /// <summary>描述行：第 i 个文本对应第 i 列，null 表示空且无编号。</summary>
        internal static NumberingRefreshRowSnapshot DescriptionRow(int rowIndex, params string[] cells)
        {
            return BuildDescriptionRow(rowIndex, null, cells);
        }

        internal static NumberingRefreshRowSnapshot DescriptionRowNative(
            int rowIndex,
            int[] nativeColumns,
            params string[] cells)
        {
            return BuildDescriptionRow(rowIndex, nativeColumns, cells);
        }

        private static NumberingRefreshRowSnapshot BuildDescriptionRow(
            int rowIndex,
            int[] nativeColumns,
            string[] cells)
        {
            var snapshots = new List<NumberingRefreshCellSnapshot>();
            for (var index = 0; index < cells.Length; index++)
            {
                var column = index + 1;
                int? number = null;
                var text = cells[index];
                if (!string.IsNullOrEmpty(text))
                {
                    var dot = text.IndexOf('.');
                    int parsed;
                    if (dot > 0 && int.TryParse(text.Substring(0, dot), out parsed))
                    {
                        number = parsed;
                    }
                }

                var native = nativeColumns != null && System.Linq.Enumerable.Contains(nativeColumns, column);
                snapshots.Add(new NumberingRefreshCellSnapshot(column, hasImage: false, leadingNumber: number, nativeNumbering: native));
            }

            return new NumberingRefreshRowSnapshot(rowIndex, snapshots);
        }
    }
}
