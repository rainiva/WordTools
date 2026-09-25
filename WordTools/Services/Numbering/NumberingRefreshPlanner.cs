using System.Collections.Generic;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 纯编号刷新计划器（计划 Task 2.4 Step 3）。
    ///
    /// 背景：历史三分支实现（regex 快路径，V2 Task 7 已删除）以
    /// 「第 1 列是否有编号」来判定描述行，
    /// 因此「编号从第 3 列开始的部分描述行」完全不走任何更新分支（实测为空操作）。
    /// 本计划器改为按「图片 → 描述」配对来推导待更新的行列坐标，规则固定为计划 Step 1 的三条：
    ///
    /// 1. 只有实际存在图片的列才参与编号（无图片的列即使已有编号也不改写，孤立编号投影为 Clear 去号）；
    /// 2. 缺失图片对应的描述格不补写编号；
    /// 3. 编号按「行序优先、列序其次」连续递增，光标之前已存在的编号只参与计数、不被改写
    ///    （执行端按 scanStart 过滤，见 <c>WordNumberingPlanExecutor</c>）。
    /// </summary>
    internal static class NumberingRefreshPlanner
    {
        internal static NumberingRefreshPlan CreatePlan(
            IReadOnlyList<NumberingRefreshRowSnapshot> rows,
            int columnCount)
        {
            var targets = new List<NumberingRefreshTarget>();
            if (rows == null || rows.Count == 0 || columnCount <= 0)
            {
                return new NumberingRefreshPlan(targets, false, false);
            }

            var ordered = new List<NumberingRefreshRowSnapshot>();
            var byRow = new Dictionary<int, NumberingRefreshRowSnapshot>();
            foreach (var row in rows)
            {
                if (row == null)
                {
                    continue;
                }

                ordered.Add(row);
                byRow[row.RowIndex] = row;
            }

            if (ordered.Count == 0)
            {
                return new NumberingRefreshPlan(targets, false, false);
            }

            ordered.Sort((left, right) => left.RowIndex.CompareTo(right.RowIndex));

            var paired = new HashSet<string>();
            var unreadableDescriptionCells = new HashSet<string>();
            var sequence = 0;
            var hasImageRows = false;

            foreach (var imageRow in ordered)
            {
                if (!imageRow.HasAnyImage)
                {
                    continue;
                }

                hasImageRows = true;

                NumberingRefreshRowSnapshot descriptionRow;
                if (!byRow.TryGetValue(imageRow.RowIndex + 1, out descriptionRow) || descriptionRow.HasAnyImage)
                {
                    // 图片行下方不是描述行（表格末尾或图片行相邻）：不猜测配对，本次不产生动作。
                    continue;
                }

                for (var column = 1; column <= columnCount; column++)
                {
                    var imageCell = imageRow.CellAt(column);
                    if (imageCell == null || !imageCell.HasImage)
                    {
                        // 规则 1/2：该列没有图片，对应描述格不参与编号。
                        continue;
                    }

                    sequence++;
                    paired.Add(PairKey(descriptionRow.RowIndex, column));

                    var descriptionCell = descriptionRow.CellAt(column);
                    if (descriptionCell == null)
                    {
                        // 图片在位但描述格读不到（合并单元格/缺列）：目标保持不变（与既有
                        // 行为一致，运行期写入会失败），Operations 投影为 Failure。
                        unreadableDescriptionCells.Add(PairKey(descriptionRow.RowIndex, column));
                    }

                    var current = descriptionCell != null ? descriptionCell.LeadingNumber : null;
                    var native = descriptionCell != null && descriptionCell.NativeNumbering;
                    targets.Add(new NumberingRefreshTarget(
                        descriptionRow.RowIndex,
                        column,
                        sequence,
                        needsWrite: current != sequence,
                        nativeNumbering: native));
                }
            }

            if (!hasImageRows)
            {
                // 没有图片行：不是本计划能解释的表格，交由既有路径。
                return new NumberingRefreshPlan(targets, false, false);
            }

            var strayCells = new List<int[]>();
            foreach (var row in ordered)
            {
                if (row.HasAnyImage)
                {
                    continue;
                }

                NumberingRefreshRowSnapshot previousRow;
                if (!byRow.TryGetValue(row.RowIndex - 1, out previousRow) || !previousRow.HasAnyImage)
                {
                    continue;
                }

                for (var column = 1; column <= columnCount; column++)
                {
                    var cell = row.CellAt(column);
                    if (cell != null && cell.LeadingNumber.HasValue && !paired.Contains(PairKey(row.RowIndex, column)))
                    {
                        // 无图片却有编号：旧结构清理场景，计划本身不处理（Operations 投影为 Clear）。
                        strayCells.Add(new[] { row.RowIndex, column });
                    }
                }
            }

            var hasStrayNumbering = strayCells.Count > 0;
            return new NumberingRefreshPlan(
                targets,
                true,
                hasStrayNumbering,
                ProjectOperations(targets, strayCells, unreadableDescriptionCells));
        }

        /// <summary>
        /// 把 Targets + 孤立编号 + 不可读描述格投影为唯一操作序列（Task 6 等价集）。
        /// 逐格语义与执行端 <c>WordNumberingPlanExecutor</c> 的现行为一致
        /// （真 Word 取证 AC-EQ-NATIVE，2026-09-25）：计划含任一原生编号格时，
        /// 所有参与格都经 NativeNumberingWriteSession 写入（文本格也会被转换为原生列表，
        /// 正确值同样逐格写入以免列表值错位）→ 全部 WriteNative；
        /// 纯文本计划里值已正确的格子跳过写入，避免无谓的撤销记录。
        /// </summary>
        private static List<NumberingRefreshOperation> ProjectOperations(
            List<NumberingRefreshTarget> targets,
            List<int[]> strayCells,
            HashSet<string> unreadableDescriptionCells)
        {
            var operations = new List<NumberingRefreshOperation>();
            var useNativeNumbering = false;
            foreach (var target in targets)
            {
                if (target.NativeNumbering)
                {
                    useNativeNumbering = true;
                    break;
                }
            }

            foreach (var target in targets)
            {
                var key = PairKey(target.RowIndex, target.ColumnIndex);
                if (unreadableDescriptionCells.Contains(key))
                {
                    // 运行期写这类格子必然 COM 失败（RecordFailure），投影为显式 Failure。
                    operations.Add(new NumberingRefreshOperation
                    {
                        Kind = NumberingOperationKind.Failure,
                        RowIndex = target.RowIndex,
                        ColumnIndex = target.ColumnIndex,
                        Number = target.Number,
                        Reason = "描述格不可读：合并单元格或缺列",
                    });
                    continue;
                }

                NumberingOperationKind kind;
                string reason;
                if (target.NativeNumbering || useNativeNumbering)
                {
                    kind = NumberingOperationKind.WriteNative;
                    reason = null;
                }
                else if (target.NeedsWrite)
                {
                    kind = NumberingOperationKind.WriteText;
                    reason = null;
                }
                else
                {
                    kind = NumberingOperationKind.Skip;
                    reason = "当前编号已是目标值";
                }

                operations.Add(new NumberingRefreshOperation
                {
                    Kind = kind,
                    RowIndex = target.RowIndex,
                    ColumnIndex = target.ColumnIndex,
                    Number = target.Number,
                    Reason = reason,
                });
            }

            foreach (var stray in strayCells)
            {
                operations.Add(new NumberingRefreshOperation
                {
                    Kind = NumberingOperationKind.Clear,
                    RowIndex = stray[0],
                    ColumnIndex = stray[1],
                    Number = null,
                    Reason = "孤立编号：无配对图片，按旧结构清理",
                });
            }

            operations.Sort(
                (left, right) => left.RowIndex != right.RowIndex
                    ? left.RowIndex.CompareTo(right.RowIndex)
                    : left.ColumnIndex.CompareTo(right.ColumnIndex));
            return operations;
        }

        private static string PairKey(int rowIndex, int columnIndex)
        {
            return rowIndex + ":" + columnIndex;
        }
    }
}
