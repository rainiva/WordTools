using System;
using WordTools.Services.Abstractions;
using WordTools.Services.Numbering;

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
            RunRefreshWithResult(undoContext, () =>
            {
                action();
                return null;
            });
        }

        internal static NumberingOperationResult RunRefreshWithResult(
            IUndoRecordContext undoContext,
            Func<NumberingOperationResult> action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            return RunCore(undoContext, RefreshRecordName, action);
        }

        public static void RunAutoNumbering(IUndoRecordContext undoContext, Action action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            RunAutoNumberingWithResult(undoContext, () =>
            {
                action();
                return null;
            });
        }

        internal static NumberingOperationResult RunAutoNumberingWithResult(
            IUndoRecordContext undoContext,
            Func<NumberingOperationResult> action)
        {
            if (action == null) throw new ArgumentNullException(nameof(action));
            return RunCore(undoContext, AutoNumberingRecordName, action);
        }

        private static NumberingOperationResult RunCore(
            IUndoRecordContext undoContext,
            string recordName,
            Func<NumberingOperationResult> action)
        {
            var result = new NumberingOperationResult();
            var scope = new WordUndoScope(undoContext, recordName);
            if (!scope.Started)
            {
                result.RecordFailure("无法开始撤销记录：" + (scope.StartError ?? "未知错误"));
                scope.Dispose();
                return result;
            }

            try
            {
                result.Merge(action() ?? new NumberingOperationResult());
            }
            finally
            {
                if (!scope.TryDispose(out var error))
                {
                    result.RecordFailure("无法结束撤销记录：" + (error ?? "未知错误"));
                }
            }

            return result;
        }
    }
}
