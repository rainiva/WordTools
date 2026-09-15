using System;
using System.Collections.Generic;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 一行的 N 列只读快照。旧的 LeftCell/RightCell 二元模型无法表达第 3、4 列，
    /// 这里用「列号 → 单元格快照」的映射取代它。
    /// </summary>
    internal sealed class TableRowSnapshot
    {
        public TableRowSnapshot(int rowIndex, IReadOnlyList<TableCellSnapshot> cells)
        {
            if (rowIndex < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(rowIndex));
            }

            RowIndex = rowIndex;
            Cells = cells ?? throw new ArgumentNullException(nameof(cells));
        }

        public int RowIndex { get; }

        public IReadOnlyList<TableCellSnapshot> Cells { get; }

        public int ColumnCount => Cells.Count;

        /// <summary>按 1 基列号取单元格快照。</summary>
        public TableCellSnapshot CellAt(int oneBasedColumn)
        {
            if (oneBasedColumn < 1 || oneBasedColumn > Cells.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(oneBasedColumn));
            }

            return Cells[oneBasedColumn - 1];
        }

        /// <summary>整行是否都是空白格。</summary>
        public bool IsEmptyRow
        {
            get
            {
                for (int i = 0; i < Cells.Count; i++)
                {
                    if (Cells[i].Kind != TableCellContentKind.Empty)
                    {
                        return false;
                    }
                }

                return Cells.Count > 0;
            }
        }

        /// <summary>整行是否为「所有列都是图片行内容」的图片行（每列都是图片）。</summary>
        public bool HasAnyImage
        {
            get
            {
                for (int i = 0; i < Cells.Count; i++)
                {
                    if (Cells[i].HasImage)
                    {
                        return true;
                    }
                }

                return false;
            }
        }

        public bool HasProtectedObject
        {
            get
            {
                for (int i = 0; i < Cells.Count; i++)
                {
                    if (Cells[i].IsProtectedObject)
                    {
                        return true;
                    }
                }

                return false;
            }
        }
    }
}
