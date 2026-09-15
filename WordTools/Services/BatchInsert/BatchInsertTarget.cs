using System;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services
{
    /// <summary>
    /// 目标表格与目标单元格的标量身份。
    /// 只保存可序列化的标量而不只依赖 COM 引用，便于在结构写入后重新比对：
    /// 行/列号会随插行整体漂移，而 Range.Start 在同一文档内是稳定锚点。
    /// </summary>
    internal sealed class BatchInsertTargetIdentity : IEquatable<BatchInsertTargetIdentity>
    {
        public BatchInsertTargetIdentity(
            string documentKey,
            int tableStart,
            int tableEnd,
            int rowIndex,
            int columnIndex,
            int cellStart)
        {
            DocumentKey = documentKey ?? string.Empty;
            TableStart = tableStart;
            TableEnd = tableEnd;
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            CellStart = cellStart;
        }

        /// <summary>文档标识（优先 FullName，未保存文档退化为 Name）。</summary>
        public string DocumentKey { get; }

        public int TableStart { get; }

        public int TableEnd { get; }

        public int RowIndex { get; }

        public int ColumnIndex { get; }

        public int CellStart { get; }

        public bool Matches(BatchInsertTargetIdentity other)
        {
            if (other == null)
            {
                return false;
            }

            return string.Equals(DocumentKey, other.DocumentKey, StringComparison.Ordinal)
                && TableStart == other.TableStart
                && TableEnd == other.TableEnd
                && RowIndex == other.RowIndex
                && ColumnIndex == other.ColumnIndex
                && CellStart == other.CellStart;
        }

        public bool Equals(BatchInsertTargetIdentity other)
        {
            return Matches(other);
        }

        public override bool Equals(object obj)
        {
            return Matches(obj as BatchInsertTargetIdentity);
        }

        public override int GetHashCode()
        {
            unchecked
            {
                int hash = DocumentKey.GetHashCode();
                hash = (hash * 397) ^ TableStart;
                hash = (hash * 397) ^ TableEnd;
                hash = (hash * 397) ^ RowIndex;
                hash = (hash * 397) ^ ColumnIndex;
                hash = (hash * 397) ^ CellStart;
                return hash;
            }
        }
    }

    /// <summary>
    /// 本次批量插图实际使用的目标。解析一次后随执行链传递，
    /// Executor 不得再读取 <c>Application.Selection</c>。
    /// </summary>
    internal sealed class BatchInsertTarget
    {
        public BatchInsertTarget(Document document, Table table, BatchInsertTargetIdentity identity)
        {
            Document = document ?? throw new ArgumentNullException(nameof(document));
            Table = table ?? throw new ArgumentNullException(nameof(table));
            Identity = identity ?? throw new ArgumentNullException(nameof(identity));
        }

        public Document Document { get; }

        public Table Table { get; }

        public BatchInsertTargetIdentity Identity { get; }

        public int RowIndex => Identity.RowIndex;

        public int ColumnIndex => Identity.ColumnIndex;
    }
}
