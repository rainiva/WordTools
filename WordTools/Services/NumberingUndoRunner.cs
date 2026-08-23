using System;
using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    /// <summary>
    /// 编号相关操作的 UndoRecord 包装，便于单元测试与复用。
    /// </summary>
    public static class NumberingUndoRunner
    {
        public const string RefreshRecordName = "刷新编号";
        public const string AutoNumberingRecordName = "自动编号";

        public static void RunRefresh(IUndoRecordContext undoContext, Action action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            using (new WordUndoScope(undoContext, RefreshRecordName))
            {
                action();
            }
        }

        public static void RunAutoNumbering(IUndoRecordContext undoContext, Action action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            using (new WordUndoScope(undoContext, AutoNumberingRecordName))
            {
                action();
            }
        }
    }
}
