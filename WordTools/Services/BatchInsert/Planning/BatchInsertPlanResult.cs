namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>
    /// 放置计划的结果。失败时 <see cref="Plan"/> 为 null 且所有动作集合（在计划内）为空，
    /// 调用方必须据此在首次写入前终止，而不是继续执行部分动作。
    /// </summary>
    internal sealed class BatchInsertPlanResult
    {
        private BatchInsertPlanResult(bool isSuccess, string rejectionCode, string message, BatchInsertPlan plan)
        {
            IsSuccess = isSuccess;
            RejectionCode = rejectionCode ?? string.Empty;
            Message = message ?? string.Empty;
            Plan = plan;
        }

        public bool IsSuccess { get; }

        public string RejectionCode { get; }

        public string Message { get; }

        public BatchInsertPlan Plan { get; }

        public static BatchInsertPlanResult Success(BatchInsertPlan plan)
        {
            return new BatchInsertPlanResult(true, string.Empty, string.Empty, plan);
        }

        public static BatchInsertPlanResult Reject(string code, string message)
        {
            return new BatchInsertPlanResult(false, code, message, null);
        }

        public static BatchInsertPlanResult Reject(BatchInsertRejectionCode code)
        {
            return new BatchInsertPlanResult(false, code.ToCode(), Describe(code), null);
        }

        /// <summary>拒绝码到用户可执行提示的映射。</summary>
        internal static string Describe(BatchInsertRejectionCode code)
        {
            switch (code)
            {
                case BatchInsertRejectionCode.NoValidFiles:
                    return "没有可用的图片文件，未做任何修改。";
                case BatchInsertRejectionCode.ColumnCountMismatch:
                    return "当前图片行的列数与“每行图片数”不一致。程序不会自动修改表格列数。请先调整表格或修改“每行图片数”，然后重试。文档未被修改。";
                case BatchInsertRejectionCode.ColumnShapeUndetermined:
                    return "无法安全确认当前图片行有几列，可能存在合并单元格或复杂表格结构。为避免改乱表格，本次没有插入图片。请把光标放到普通、未合并的图片行后重试。";
                case BatchInsertRejectionCode.ComplexStructure:
                    return "表格结构过于复杂（存在合并或受保护对象），无法安全自动调整，已停止且未做任何修改。";
                case BatchInsertRejectionCode.ContinuationNotSupportedForFolder:
                    return "接续插图仅支持「选择文件」；插入文件夹会创建分组标题行，无法从当前行中间安全接续。";
                case BatchInsertRejectionCode.TargetColumnOutOfRange:
                    return "光标所在列超出本次每行图片数。请将光标向左移动或调整每行数量。";
                case BatchInsertRejectionCode.TargetUnreadable:
                    return "无法读取光标所在单元格，已停止且未做任何修改。请移动光标到空白或 N/A 占位格。";
                case BatchInsertRejectionCode.TargetMerged:
                    return "光标位于合并单元格，无法确定接续位置。请移动到单一未合并的图片格。";
                case BatchInsertRejectionCode.TargetProtectedObject:
                    return "光标所在单元格包含书签、内容控件、批注、修订或嵌套表等受保护内容，已停止且未做任何修改。";
                case BatchInsertRejectionCode.TargetHasImage:
                    return "光标所在单元格已有图片。接续不会覆盖已有图片，请移动到空白格或 N/A 占位格。";
                case BatchInsertRejectionCode.TargetTextNotPlaceholder:
                    return "光标所在单元格已有文字。接续只接受空白格或内容为 N/A 的占位格，不会覆盖你的文字。";
                case BatchInsertRejectionCode.TargetFieldNotPlaceholder:
                    return "光标所在单元格含有域。接续不会覆盖含域内容，请移动到空白格或纯文本 N/A 占位格。";
                case BatchInsertRejectionCode.TargetRowUnrecognized:
                    return "无法把光标所在行识别为图片行或整行空白的图片行（可能位于描述行或标题行）。请移动到图片行中的空白或 N/A 格。";
                case BatchInsertRejectionCode.TargetDescriptionRowMissing:
                    return "本次需要写入描述，但光标所在图片行下方不是可识别的描述行，无法确定新行的插入位置。请先确认该图片行下方存在描述行，或改用不写描述的方式。";
                default:
                    return "无法安全执行本次批量插图，已停止且未做任何修改。";
            }
        }
    }

    /// <summary>
    /// 计划拒绝码。取值固定，便于自动化断言与用户提示映射。
    /// </summary>
    internal enum BatchInsertRejectionCode
    {
        None,
        NoValidFiles,
        ColumnCountMismatch,

        /// <summary>列形无法可靠判定（无可信普通行、合并、不可读或宽度读不出）。</summary>
        ColumnShapeUndetermined,

        ComplexStructure,
        ContinuationNotSupportedForFolder,
        TargetColumnOutOfRange,
        TargetUnreadable,
        TargetMerged,
        TargetProtectedObject,
        TargetHasImage,
        TargetTextNotPlaceholder,
        TargetFieldNotPlaceholder,
        TargetRowUnrecognized,

        /// <summary>接续需要写描述，但目标图片行下方不是可识别的描述行。</summary>
        TargetDescriptionRowMissing
    }

    /// <summary>
    /// 拒绝码到固定字符串的映射；自动化断言只依赖这些常量。
    /// </summary>
    internal static class BatchInsertRejectionCodeExtensions
    {
        internal static string ToCode(this BatchInsertRejectionCode code)
        {
            switch (code)
            {
                case BatchInsertRejectionCode.NoValidFiles: return "NO_VALID_FILES";
                case BatchInsertRejectionCode.ColumnCountMismatch: return "COLUMN_COUNT_MISMATCH";
                case BatchInsertRejectionCode.ColumnShapeUndetermined: return "COLUMN_SHAPE_UNDETERMINED";
                case BatchInsertRejectionCode.ComplexStructure: return "COMPLEX_STRUCTURE";
                case BatchInsertRejectionCode.ContinuationNotSupportedForFolder: return "CONTINUATION_NOT_SUPPORTED_FOR_FOLDER";
                case BatchInsertRejectionCode.TargetColumnOutOfRange: return "TARGET_COLUMN_OUT_OF_RANGE";
                case BatchInsertRejectionCode.TargetUnreadable: return "TARGET_UNREADABLE";
                case BatchInsertRejectionCode.TargetMerged: return "TARGET_MERGED";
                case BatchInsertRejectionCode.TargetProtectedObject: return "TARGET_PROTECTED_OBJECT";
                case BatchInsertRejectionCode.TargetHasImage: return "TARGET_HAS_IMAGE";
                case BatchInsertRejectionCode.TargetTextNotPlaceholder: return "TARGET_TEXT_NOT_PLACEHOLDER";
                case BatchInsertRejectionCode.TargetFieldNotPlaceholder: return "TARGET_FIELD_NOT_PLACEHOLDER";
                case BatchInsertRejectionCode.TargetRowUnrecognized: return "TARGET_ROW_UNRECOGNIZED";
                case BatchInsertRejectionCode.TargetDescriptionRowMissing: return "TARGET_DESCRIPTION_ROW_MISSING";
                default: return string.Empty;
            }
        }
    }
}
