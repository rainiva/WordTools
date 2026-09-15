using System.Collections.Generic;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 纯编号刷新计划器（计划 Task 2.4 Step 3）。
    ///
    /// 背景：既有 <see cref="NumberingRefreshPipeline"/> 以「第 1 列是否有编号」来判定描述行，
    /// 因此「编号从第 3 列开始的部分描述行」完全不走任何更新分支（实测为空操作）。
    /// 本计划器改为按「图片 → 描述」配对来推导待更新的行列坐标，规则固定为计划 Step 1 的三条：
    ///
    /// 1. 只有实际存在图片的列才参与编号（无图片的列即使已有编号也不改动，由调用方按旧路径处理）；
    /// 2. 缺失图片对应的描述格不补写编号；
    /// 3. 编号按「行序优先、列序其次」连续递增，光标之前已存在的编号只参与计数、不被改写
    ///    （是否写入由调用方按光标行决定）。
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

            var hasStrayNumbering = false;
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
                        // 无图片却有编号：旧结构清理场景，计划不处理。
                        hasStrayNumbering = true;
                        break;
                    }
                }

                if (hasStrayNumbering)
                {
                    break;
                }
            }

            return new NumberingRefreshPlan(targets, true, hasStrayNumbering);
        }

        private static string PairKey(int rowIndex, int columnIndex)
        {
            return rowIndex + ":" + columnIndex;
        }
    }
}
