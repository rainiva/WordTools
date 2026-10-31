using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 编号刷新命令：全仓唯一刷新入口（Ribbon 与自动化 E2E 皆经此形状）。
    ///
    /// <see cref="IsCancellationRequested"/> 可为 null（不取消）；取消只在操作边界生效，
    /// 剩余操作不再执行。
    /// </summary>
    internal sealed class NumberingRefreshCommand
    {
        internal object Table { get; set; }

        internal object Document { get; set; }

        /// <summary>消息泵之前捕获的起始行；省略时由显式表格上下文在执行前捕获。</summary>
        internal int? ScanStartRow { get; set; }

        /// <summary>1=左对齐，2=居中，3=右对齐（与既有 Ribbon 入口约定一致）。</summary>
        internal int Alignment { get; set; }

        internal Action<string> Progress { get; set; }

        internal Func<bool> IsCancellationRequested { get; set; }
    }

    /// <summary>快照读取结果：行集合 + 列数。</summary>
    internal struct NumberingSnapshotReadResult
    {
        internal IReadOnlyList<NumberingRefreshRowSnapshot> Rows;
        internal int ColumnCount;
    }

    /// <summary>
    /// COM 只读快照接缝：<see cref="WordNumberingSnapshotReader"/> 把表格读成 planner
    /// 的纯输入；测试侧以假快照驱动同一 planner/executor 语义（INV-TEST-HEADLESS）。
    /// </summary>
    internal interface INumberingSnapshotReader
    {
        NumberingSnapshotReadResult ReadRows(object table);
    }

    /// <summary>
    /// Word 宿主环境接缝：光标定位、ScreenUpdating 保存/恢复、对齐映射与 UI 泵送。
    /// 生产实现 <see cref="WordNumberingExecutionAdapter"/> 只碰 COM；测试注入替身。
    /// </summary>
    internal interface INumberingRefreshExecutionAdapter
    {
        int GetScanStartRow(object table);

        /// <summary>进入执行区：保存原始 ScreenUpdating 并置 false。</summary>
        void BeginScreenUpdating(object table);

        void EndScreenUpdating(object table);

        void PumpUi(object table);

        WdParagraphAlignment ToAlignment(int alignment);
    }
}
