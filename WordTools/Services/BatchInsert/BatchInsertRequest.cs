using System;
using System.Collections.Generic;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图来源模式。执行层自有枚举，不复用请求层的 <c>InsertPhotosRequestMode</c>：
    /// 两者语义不同（前者是已校验的执行计划来源，后者是入口意图合同），禁止互相解释。
    /// </summary>
    internal enum BatchInsertSourceMode
    {
        Folder,
        SelectedFiles
    }

    /// <summary>
    /// 单次批量插图的完整请求。选项不可变，模式与来源路径随请求一起流转，
    /// 使 ProgressService / Coordinator 不再需要十来个位置参数逐层转发。
    /// </summary>
    internal sealed class BatchInsertRequest
    {
        public BatchInsertRequest(
            BatchInsertSourceMode mode,
            string sourcePath,
            IReadOnlyList<BatchInsertGroup> groups,
            BatchInsertOptions options)
        {
            Mode = mode;
            SourcePath = sourcePath ?? string.Empty;
            Groups = groups ?? throw new ArgumentNullException(nameof(groups));
            Options = options ?? throw new ArgumentNullException(nameof(options));
        }

        public BatchInsertSourceMode Mode { get; }

        /// <summary>文件夹模式的根目录，或选择文件模式的父目录；仅用于日志与展示。</summary>
        public string SourcePath { get; }

        public IReadOnlyList<BatchInsertGroup> Groups { get; }

        public BatchInsertOptions Options { get; }

        public bool IsFolderMode => Mode == BatchInsertSourceMode.Folder;

        /// <summary>本次请求是否为续插（从光标处接续）。选模式与运行生命周期共用这一个判据。</summary>
        public bool IsContinuation => Options.ContinueFromCursor;

        /// <summary>本次请求涉及的图片总数。</summary>
        public int CountFiles()
        {
            int total = 0;
            for (int i = 0; i < Groups.Count; i++)
            {
                var group = Groups[i];
                total += group?.Files?.Length ?? 0;
            }

            return total;
        }
    }
}
