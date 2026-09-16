using System;
using System.Collections.Generic;

namespace WordTools.Services.Tables
{
    /// <summary>新增行可以采取的处置方式（发布阻断修复计划 Task 7.2 Step 2）。</summary>
    internal enum InsertedRowShapeDecision
    {
        /// <summary>新行已经是 N 列：只验证，不拆分。</summary>
        VerifyOnly,

        /// <summary>新行只有一个空白且无保护对象的单元格：按可信模板拆分并恢复宽度。</summary>
        SplitAndRestore,

        /// <summary>形态不可安全恢复：整次失败，由调用方的恢复会话回滚。</summary>
        Reject
    }

    /// <summary>
    /// 「操作自有新行」列形恢复的纯判定规则。
    ///
    /// 为什么单独成文件：真正的 COM 写入在 <c>TableStructureService.TryInsertRowsWithShape</c> 里，
    /// 而「哪些形态允许恢复」是安全边界，必须能脱离 Word 穷举。
    ///
    /// 允许恢复的形态只有两种（Task 7.2 Step 2，刻意收得很紧）：
    /// 1. 新行已经是 N 列 —— 只验证；
    /// 2. 新行恰好 1 个空白、无保护对象的单元格，且模板是可信 N 列 —— 拆分并恢复宽度。
    ///
    /// 2–3 个异常格、多于 N 格、0 格、含内容或含保护对象一律失败：
    /// 这些形态通常意味着更复杂的横向/纵向合并，逐格推断列边界已经超出「唯一例外」的安全范围。
    /// </summary>
    internal static class InsertedRowShapePolicy
    {
        /// <summary>单格宽度容差（point），与真实 Word 闸门 TSG-11 的判定一致。</summary>
        internal const float PerCellWidthTolerancePoints = 0.5f;

        /// <summary>整行总宽度容差（point）。</summary>
        internal const float RowWidthTolerancePoints = 1.0f;

        internal const string ReasonNoTrustedTemplate = "ROW_SHAPE_UNDETERMINED";
        internal const string ReasonUnsupportedCellCount = "ROW_SHAPE_UNSUPPORTED";
        internal const string ReasonNotBlankOrProtected = "ROW_SHAPE_NOT_BLANK";
        internal const string ReasonWidthOutOfTolerance = "ROW_WIDTH_OUT_OF_TOLERANCE";
        internal const string ReasonOwnershipViolated = "ROW_SHAPE_OWNERSHIP_VIOLATED";

        /// <summary>
        /// <paramref name="physicalCellCount"/> 是该行按物理格数读到的单元格数（不是整表列数）。
        /// <paramref name="blankAndUnprotected"/> 必须由只读巡检得出：空白、无图片/域/书签/
        /// 内容控件/批注/修订/嵌套表。
        /// </summary>
        internal static InsertedRowShapeDecision Decide(
            int physicalCellCount,
            int expectedColumns,
            bool blankAndUnprotected,
            out string reason)
        {
            reason = null;

            if (expectedColumns < 1 || expectedColumns > TableColumnShapePolicy.MaxTrustedColumnCount)
            {
                reason = ReasonNoTrustedTemplate;
                return InsertedRowShapeDecision.Reject;
            }

            if (physicalCellCount == expectedColumns)
            {
                // 已经匹配：只验证，绝不为了「更整齐」而拆分。
                if (!blankAndUnprotected)
                {
                    reason = ReasonNotBlankOrProtected;
                    return InsertedRowShapeDecision.Reject;
                }

                return InsertedRowShapeDecision.VerifyOnly;
            }

            if (physicalCellCount == 1)
            {
                if (!blankAndUnprotected)
                {
                    reason = ReasonNotBlankOrProtected;
                    return InsertedRowShapeDecision.Reject;
                }

                return InsertedRowShapeDecision.SplitAndRestore;
            }

            reason = ReasonUnsupportedCellCount;
            return InsertedRowShapeDecision.Reject;
        }

        /// <summary>
        /// 恢复后的宽度必须落在容差内。返回 null 表示通过，否则返回可读的违规描述。
        /// 宽度来源只有可信模板的逐格宽度，绝不按整表平均宽度猜测。
        /// </summary>
        internal static string WidthToleranceViolation(
            IReadOnlyList<float> expected, IReadOnlyList<float> actual)
        {
            if (expected == null || actual == null || actual.Count != expected.Count)
            {
                return string.Format(
                    "期望 {0} 个单元格宽度，实际读到 {1} 个。",
                    expected == null ? 0 : expected.Count,
                    actual == null ? 0 : actual.Count);
            }

            float total = 0f;
            for (var index = 0; index < expected.Count; index++)
            {
                var delta = Math.Abs(expected[index] - actual[index]);
                total += delta;
                if (delta > PerCellWidthTolerancePoints)
                {
                    return string.Format(
                        "第 {0} 格宽度偏差 {1:0.###} pt，超过 {2} pt 容差（期望 {3:0.###}，实际 {4:0.###}）。",
                        index + 1, delta, PerCellWidthTolerancePoints, expected[index], actual[index]);
                }
            }

            if (total > RowWidthTolerancePoints)
            {
                return string.Format(
                    "整行宽度偏差合计 {0:0.###} pt，超过 {1} pt 容差。", total, RowWidthTolerancePoints);
            }

            return null;
        }
    }
}
