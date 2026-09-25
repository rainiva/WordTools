using System.Collections.Generic;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 编号刷新计划器的输入：一列在「是否参与编号」判定中需要的全部只读信息。
    ///
    /// 这些类型刻意不携带任何 COM 依赖，便于纯函数测试与真实 Word 路径共用同一套规则
    /// （计划 Task 2.4 Step 1/Step 3）。
    /// </summary>
    internal sealed class NumberingRefreshCellSnapshot
    {
        public NumberingRefreshCellSnapshot(int columnIndex, bool hasImage, int? leadingNumber, bool nativeNumbering)
        {
            ColumnIndex = columnIndex;
            HasImage = hasImage;
            LeadingNumber = leadingNumber;
            NativeNumbering = nativeNumbering;
        }

        /// <summary>1 基列号。</summary>
        public int ColumnIndex { get; }

        /// <summary>该列在对应的图片行里是否真的有图片。缺失图片的描述格不得补写编号。</summary>
        public bool HasImage { get; }

        /// <summary>描述格当前的前导编号；空串、纯文本、N/A 等一律为 null。</summary>
        public int? LeadingNumber { get; }

        /// <summary>该格是否为 Word 原生编号（SEQ 域）。</summary>
        public bool NativeNumbering { get; }
    }

    /// <summary>一行的只读快照。列读不到（合并单元格等）时不放入集合，视为不参与编号。</summary>
    internal sealed class NumberingRefreshRowSnapshot
    {
        private readonly Dictionary<int, NumberingRefreshCellSnapshot> _cells;

        public NumberingRefreshRowSnapshot(int rowIndex, IEnumerable<NumberingRefreshCellSnapshot> cells)
        {
            RowIndex = rowIndex;
            _cells = new Dictionary<int, NumberingRefreshCellSnapshot>();
            if (cells != null)
            {
                foreach (var cell in cells)
                {
                    if (cell != null)
                    {
                        _cells[cell.ColumnIndex] = cell;
                    }
                }
            }
        }

        /// <summary>1 基行号。</summary>
        public int RowIndex { get; }

        public NumberingRefreshCellSnapshot CellAt(int columnIndex)
        {
            NumberingRefreshCellSnapshot cell;
            return _cells.TryGetValue(columnIndex, out cell) ? cell : null;
        }

        /// <summary>该行是否有任意一列含图片（即图片行）。</summary>
        public bool HasAnyImage
        {
            get
            {
                foreach (var cell in _cells.Values)
                {
                    if (cell.HasImage)
                    {
                        return true;
                    }
                }

                return false;
            }
        }
    }

    /// <summary>计划中的一条动作：把 <see cref="Number"/> 写到 (RowIndex, ColumnIndex)。</summary>
    internal sealed class NumberingRefreshTarget
    {
        public NumberingRefreshTarget(int rowIndex, int columnIndex, int number, bool needsWrite, bool nativeNumbering)
        {
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            Number = number;
            NeedsWrite = needsWrite;
            NativeNumbering = nativeNumbering;
        }

        public int RowIndex { get; }

        public int ColumnIndex { get; }

        /// <summary>该参与格应有的编号（按行序、列序连续递增）。</summary>
        public int Number { get; }

        /// <summary>当前值已经等于目标值：文本编号可以跳过写入，避免无谓的撤销记录。</summary>
        public bool NeedsWrite { get; }

        public bool NativeNumbering { get; }
    }

    /// <summary>纯计划结果。</summary>
    internal sealed class NumberingRefreshPlan
    {
        private readonly List<NumberingRefreshTarget> _targets;
        private readonly List<NumberingRefreshOperation> _operations;

        internal NumberingRefreshPlan(
            List<NumberingRefreshTarget> targets,
            bool hasImageRows,
            bool hasStrayNumbering,
            List<NumberingRefreshOperation> operations = null)
        {
            _targets = targets ?? new List<NumberingRefreshTarget>();
            _operations = operations ?? new List<NumberingRefreshOperation>();
            HasImageRows = hasImageRows;
            HasStrayNumbering = hasStrayNumbering;
        }

        /// <summary>所有参与编号的格子（含当前值已正确的格子），按行序、列序排列。</summary>
        public IReadOnlyList<NumberingRefreshTarget> Targets => _targets;

        /// <summary>
        /// 逐操作投影（Task 6 等价集）：按 (行, 列) 排序的唯一操作序列，
        /// 只含 Clear/WriteText/WriteNative/Skip/Failure。既有成员语义不变：
        /// - 目标格当前值已正确（且计划不含原生编号）→ Skip；
        /// - 计划含原生编号时正确值也强制逐格写入（避免列表值错位）→ WriteNative/WriteText；
        /// - 孤立编号（无配对图片却带编号）→ Clear，同时 <see cref="HasStrayNumbering"/> 为 true；
        /// - 图片在位但描述格不可读（合并单元格/缺列）→ Failure。
        /// </summary>
        public IReadOnlyList<NumberingRefreshOperation> Operations => _operations;

        public bool HasImageRows { get; }

        /// <summary>
        /// 存在「没有对应图片却已有编号」的描述格：属于旧结构清理场景。
        /// 计划以 <c>Clear</c> 操作显式处理（剥离编号前缀、保留文本），
        /// Task 7 后不存在「回退旧路径」语义。
        /// </summary>
        public bool HasStrayNumbering { get; }

        public int ParticipatingCellCount => _targets.Count;

        public bool HasNativeNumbering
        {
            get
            {
                foreach (var target in _targets)
                {
                    if (target.NativeNumbering)
                    {
                        return true;
                    }
                }

                return false;
            }
        }

        public int PendingWriteCount
        {
            get
            {
                var count = 0;
                foreach (var target in _targets)
                {
                    if (target.NeedsWrite)
                    {
                        count++;
                    }
                }

                return count;
            }
        }
    }
}
