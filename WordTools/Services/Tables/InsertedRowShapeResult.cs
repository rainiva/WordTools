using System;
using System.Collections.Generic;

namespace WordTools.Services.Tables
{
    /// <summary>本次插入实际采用的列形处置。</summary>
    internal enum InsertedRowShapeDisposition
    {
        /// <summary>新行直接继承了 N 列，只做了验证。</summary>
        InheritedMatch,

        /// <summary>新行继承了异常列形，已按可信模板拆分并恢复宽度。</summary>
        NormalizedOwnedRow
    }

    /// <summary>
    /// 「插入 + 列形恢复」的结果（发布阻断修复计划 Task 7.2）。
    ///
    /// 只描述本次调用自己插入的行：<see cref="OwnedRowIndices"/> 是所有权证据，
    /// 调用方可以据此断言恢复从未触及操作开始前就存在的行。
    /// </summary>
    internal sealed class InsertedRowShapeResult
    {
        private InsertedRowShapeResult(
            bool isSuccess,
            InsertedRowShapeDisposition disposition,
            IReadOnlyList<int> ownedRowIndices,
            string code,
            string message)
        {
            IsSuccess = isSuccess;
            Disposition = disposition;
            OwnedRowIndices = ownedRowIndices ?? new int[0];
            Code = code ?? string.Empty;
            Message = message ?? string.Empty;
        }

        internal bool IsSuccess { get; }

        internal InsertedRowShapeDisposition Disposition { get; }

        /// <summary>本次调用物理插入的行号（1 基）。恢复只允许发生在这个范围内。</summary>
        internal IReadOnlyList<int> OwnedRowIndices { get; }

        /// <summary>失败码；成功时为空。取值固定，便于自动化断言。</summary>
        internal string Code { get; }

        internal string Message { get; }

        internal static InsertedRowShapeResult Success(
            InsertedRowShapeDisposition disposition, IReadOnlyList<int> ownedRowIndices)
        {
            return new InsertedRowShapeResult(true, disposition, ownedRowIndices, string.Empty, string.Empty);
        }

        internal static InsertedRowShapeResult Reject(
            string code, string message, IReadOnlyList<int> ownedRowIndices = null)
        {
            return new InsertedRowShapeResult(
                false, InsertedRowShapeDisposition.InheritedMatch, ownedRowIndices, code, message);
        }
    }
}
