using System;
using System.Collections.Generic;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 多行插入的所有权范围推导（发布阻断修复 Task 3）。
    ///
    /// 为什么单独成文件：所有权范围是安全边界，必须能脱离 Word 穷举。范围只允许由
    /// 「插入前确认的起点 + 行数增量核对后的数量」推导——插入循环里读到的新行
    /// <c>Index</c> 是 transient 值，绝不作为最终所有权来源。
    ///
    /// 返回范围不重复、严格递增且连续：[firstOwnedRow .. firstOwnedRow + count - 1]。
    /// </summary>
    internal static class InsertedRowOwnershipPolicy
    {
        internal static IReadOnlyList<int> CreateOwnedRange(int firstOwnedRow, int count)
        {
            if (firstOwnedRow < 1)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(firstOwnedRow), firstOwnedRow, "行号是 1 基，必须 >= 1。");
            }

            if (count < 1)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(count), count, "本次插入至少要拥有 1 行。");
            }

            var range = new int[count];
            for (var index = 0; index < count; index++)
            {
                range[index] = firstOwnedRow + index;
            }

            return range;
        }
    }
}
