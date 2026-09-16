using System;
using System.Collections.Generic;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 一行的「列形信号」：只读检查得到的原始事实，不含任何判定结论。
    ///
    /// 把 COM 读取与判定分开，是为了让判定规则能在纯测试工程里穷举
    /// （不需要 Word，也不需要 PIA）：COM 侧只负责把一行读成这些信号。
    /// </summary>
    internal sealed class TableColumnShapeRowSignals
    {
        internal TableColumnShapeRowSignals(
            int cellCount,
            bool hasMergeSignal,
            bool hasUnreadableSignal,
            bool widthsReadable,
            IReadOnlyList<float> cellWidths)
        {
            CellCount = cellCount;
            HasMergeSignal = hasMergeSignal;
            HasUnreadableSignal = hasUnreadableSignal;
            WidthsReadable = widthsReadable;
            CellWidths = cellWidths ?? new float[0];
        }

        /// <summary>该行物理单元格数（<c>Row.Cells.Count</c>），不是整表 <c>Columns.Count</c>。</summary>
        internal int CellCount { get; }

        /// <summary>任一格出现横向/纵向合并信号。</summary>
        internal bool HasMergeSignal { get; }

        /// <summary>任一格不可读。</summary>
        internal bool HasUnreadableSignal { get; }

        /// <summary>每一格的宽度是否都读到了。</summary>
        internal bool WidthsReadable { get; }

        internal IReadOnlyList<float> CellWidths { get; }
    }

    /// <summary>
    /// 写前捕获的列形事实（发布阻断修复计划 Task 6.2）。
    ///
    /// 设计约束：
    /// - 只描述「本次可信普通图片行」的列形，不描述整表；
    ///   整表 <c>Table.Columns.Count</c> 在混合宽度表里不可靠，只允许作为诊断字段出现。
    /// - 不可变：一旦捕获，后续新行恢复与后置条件都以它为准。
    /// - <see cref="CellWidths"/> 是新行恢复时唯一允许继承的宽度来源；
    ///   没有它就只能拒绝，不得按整表平均宽度猜测。
    /// </summary>
    internal sealed class TableColumnShapeSnapshot
    {
        private static readonly float[] NoWidths = new float[0];

        private TableColumnShapeSnapshot(
            TableColumnShapeStatus status,
            int? actualColumnCount,
            IReadOnlyList<float> cellWidths,
            int templateRowIndex,
            string reasonCode)
        {
            Status = status;
            ActualColumnCount = actualColumnCount;
            CellWidths = cellWidths ?? NoWidths;
            TemplateRowIndex = templateRowIndex;
            ReasonCode = reasonCode ?? string.Empty;
        }

        internal TableColumnShapeStatus Status { get; }

        /// <summary>可信模板行的列数；<see cref="TableColumnShapeStatus.Undetermined"/> 时为 null。</summary>
        internal int? ActualColumnCount { get; }

        /// <summary>可信模板行每格宽度（Word 返回的 point 值）。</summary>
        internal IReadOnlyList<float> CellWidths { get; }

        /// <summary>可信模板行号（1 基）；未捕获时为 0。</summary>
        internal int TemplateRowIndex { get; }

        /// <summary>无法判定时的原因码，用于诊断与自动化断言；判定成功时为空。</summary>
        internal string ReasonCode { get; }

        internal bool IsExactMatch => Status == TableColumnShapeStatus.ExactMatch;

        /// <summary>是否捕获到了可信普通行（<see cref="TableColumnShapeStatus.Undetermined"/> 之外都算）。</summary>
        internal bool HasTrustedTemplate => Status != TableColumnShapeStatus.Undetermined;

        /// <summary>无法判定：没有可信模板行，或它的列形读不出来。</summary>
        internal static TableColumnShapeSnapshot Undetermined(string reasonCode)
        {
            return new TableColumnShapeSnapshot(
                TableColumnShapeStatus.Undetermined,
                null,
                NoWidths,
                templateRowIndex: 0,
                reasonCode: reasonCode);
        }

        /// <summary>
        /// 由已验证可信的普通行构造。列数与请求一致即 <see cref="TableColumnShapeStatus.ExactMatch"/>，
        /// 否则是 <see cref="TableColumnShapeStatus.Mismatch"/>——两者都不是错误，
        /// 区别只在调用方要不要继续。
        /// </summary>
        internal static TableColumnShapeSnapshot FromTrustedRow(
            int templateRowIndex,
            IReadOnlyList<float> cellWidths,
            int requestedColumns)
        {
            if (cellWidths == null || cellWidths.Count == 0)
            {
                throw new ArgumentException("可信行的宽度不能为空。", nameof(cellWidths));
            }

            var status = cellWidths.Count == requestedColumns
                ? TableColumnShapeStatus.ExactMatch
                : TableColumnShapeStatus.Mismatch;

            return new TableColumnShapeSnapshot(
                status,
                cellWidths.Count,
                cellWidths,
                templateRowIndex,
                reasonCode: string.Empty);
        }
    }

    /// <summary>
    /// 列形判定规则（纯函数）。唯一允许的输入是 <see cref="TableColumnShapeRowSignals"/>。
    ///
    /// 可信模板行的条件（发布阻断修复计划 Task 6.2 Step 1，必须同时满足）：
    /// 行可读、<c>Cells.Count</c> 为 1–4、无横向/纵向合并信号、每格宽度可读。
    /// 任一条件不成立即 <see cref="TableColumnShapeStatus.Undetermined"/>，不得猜测，
    /// 也不得去整表扫描「看起来差不多」的替代模板行。
    /// </summary>
    internal static class TableColumnShapePolicy
    {
        /// <summary>可信模板行的最大列数：产品只支持每行 1–4 张图片。</summary>
        internal const int MaxTrustedColumnCount = 4;

        internal const string ReasonRowNotCaptured = "ROW_NOT_CAPTURED";
        internal const string ReasonRowUnreadable = "ROW_UNREADABLE";
        internal const string ReasonMerged = "MERGED";
        internal const string ReasonCellCountOutOfRange = "CELL_COUNT_OUT_OF_RANGE";
        internal const string ReasonWidthUnreadable = "WIDTH_UNREADABLE";

        internal static TableColumnShapeSnapshot Classify(
            TableColumnShapeRowSignals signals,
            int templateRowIndex,
            int requestedColumns)
        {
            if (signals == null)
            {
                return TableColumnShapeSnapshot.Undetermined(ReasonRowNotCaptured);
            }

            if (signals.HasUnreadableSignal)
            {
                return TableColumnShapeSnapshot.Undetermined(ReasonRowUnreadable);
            }

            if (signals.HasMergeSignal)
            {
                // 合并行里的 Cell 数量不代表普通列数，绝不能当模板。
                return TableColumnShapeSnapshot.Undetermined(ReasonMerged);
            }

            if (signals.CellCount < 1 || signals.CellCount > MaxTrustedColumnCount)
            {
                return TableColumnShapeSnapshot.Undetermined(ReasonCellCountOutOfRange);
            }

            if (!signals.WidthsReadable || signals.CellWidths.Count != signals.CellCount)
            {
                return TableColumnShapeSnapshot.Undetermined(ReasonWidthUnreadable);
            }

            return TableColumnShapeSnapshot.FromTrustedRow(
                templateRowIndex, signals.CellWidths, requestedColumns);
        }
    }
}
