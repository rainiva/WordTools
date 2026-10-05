using System;

namespace WordTools.Services.Adapters
{
    internal enum OwnedUndoRecordState { Unknown, Empty, Owned }

    /// <summary>空的自定义记录不进入 Word 撤销栈，不能用“已开始记录”推断 Undo 的归属。</summary>
    internal static class OwnedUndoRecordPolicy
    {
        internal static string ChooseRecordName(string baseName, string priorTop)
        {
            // 禁用的 Undo 控件没有可读首项；独立标识避免把后来变为可用的旧同名记录当成本次写入。
            if (priorTop == null) return baseName + "（" + Guid.NewGuid().ToString("N") + "）";
            return string.Equals(baseName, priorTop, StringComparison.Ordinal) ? baseName + "（本次）" : baseName;
        }

        internal static OwnedUndoRecordState Classify(string priorTop, string recordName, string actualTop)
        {
            if (string.IsNullOrEmpty(recordName) || string.Equals(priorTop, recordName, StringComparison.Ordinal))
                return OwnedUndoRecordState.Unknown;
            if (string.Equals(actualTop, recordName, StringComparison.Ordinal)) return OwnedUndoRecordState.Owned;
            if (string.Equals(actualTop, priorTop, StringComparison.Ordinal)) return OwnedUndoRecordState.Empty;
            return OwnedUndoRecordState.Unknown;
        }
    }
}
