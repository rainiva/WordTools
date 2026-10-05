using System;
using System.Diagnostics;
using System.Collections.Generic;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 一次批量插图运行的结束口径。取值必须与基准日志的历史字面量逐字一致，
    /// 因此这里用常量而不是枚举：日志、收据与测试都按字符串核对。
    /// </summary>
    internal static class BatchInsertRunStatus
    {
        /// <summary>全部计划项完成。</summary>
        internal const string Completed = "Completed";

        /// <summary>完成但存在需要告知用户的合并单元格/覆盖告警。</summary>
        internal const string CompletedWithWarnings = "CompletedWithWarnings";

        /// <summary>完成但存在未成功的图片项。</summary>
        internal const string CompletedWithFailures = "CompletedWithFailures";

        /// <summary>首次写入之前被闸门拒绝，文档未被修改。</summary>
        internal const string Rejected = "Rejected";

        /// <summary>用户取消（ESC 或开工确认被否决）。</summary>
        internal const string Cancelled = "Cancelled";

        /// <summary>致命失败，且文档已整次回滚到执行前。</summary>
        internal const string Rollbacked = "Rollbacked";

        /// <summary>致命失败且回滚失败：发布阻断级，必须人工检查文档。</summary>
        internal const string RollbackFailed = "RollbackFailed";

        /// <summary>致命失败但没有恢复边界可回滚（列数已匹配的普通运行）。</summary>
        internal const string Error = "Error";
    }

    /// <summary>
    /// 一次运行的生命周期结论。
    ///
    /// 所有权划分（V2 Task 10）：
    /// - 会话写入 <see cref="Status"/> 骨架（闸门拒绝、回滚失败、取消、致命失败）
    ///   与 <see cref="BenchmarkError"/>；
    /// - 模式在结果呈现时可以把完成态细化为 <see cref="CompletedWithWarnings"/> /
    ///   <see cref="CompletedWithFailures"/>（这两者的判据依赖执行期上下文，只有模式知道）；
    /// - <see cref="Audit"/> 由会话在收尾时唯一构造。
    /// </summary>
    internal sealed class BatchInsertRunResult
    {
        internal BatchInsertRunResult(BatchInsertRequest request)
        {
            Request = request;
        }

        internal BatchInsertRequest Request { get; }

        internal string Status { get; set; }

        /// <summary>面向用户的失败/拒绝原因。</summary>
        internal string ErrorMessage { get; set; }

        /// <summary>
        /// 写入基准日志的原因字段。历史差异（用户裁定各自保留）：普通模式会把
        /// 「未确认表格结构变更」写进这里，接续模式只写状态不写原因。
        /// </summary>
        internal string BenchmarkError { get; set; }

        internal bool Cancelled { get; set; }

        internal int SuccessCount { get; set; }

        internal int FailureCount { get; set; }

        internal int ProcessedCount { get; set; }

        internal int MergedCellCount { get; set; }

        internal int InsertedOwnedRowCount { get; set; }

        internal int NormalizedOwnedRowCount { get; set; }

        internal IReadOnlyList<string> ObservedPassiveNumberingChanges { get; set; }
            = BatchInsertRunAudit.SnapshotObservedChanges(null);

        internal BatchInsertRunAudit Audit { get; set; }
    }

    /// <summary>
    /// 一次运行的诊断载体：秒表、分段耗时与细粒度计时。
    ///
    /// 它刻意独立于生命周期结论：普通模式会填满分段耗时，接续模式从来不填，
    /// 于是基准日志里接续的计时字段保持历史口径（用户裁定：各自现状保留）。
    /// </summary>
    internal sealed class BatchInsertRunTelemetry
    {
        private bool _frozen;

        internal BatchInsertRunTelemetry(InsertionPerformanceDiagnostics diagnostics)
        {
            Diagnostics = diagnostics ?? throw new ArgumentNullException(nameof(diagnostics));
            Total = Stopwatch.StartNew();
            Stage = Stopwatch.StartNew();
        }

        internal InsertionPerformanceDiagnostics Diagnostics { get; }

        /// <summary>整次运行耗时（含闸门与写前准备，不含收尾），对应历史 <c>stopwatch</c>。</summary>
        internal Stopwatch Total { get; }

        /// <summary>从进入执行段起的耗时，对应历史 <c>sw</c>。</summary>
        internal Stopwatch Stage { get; }

        internal long T0 { get; set; }

        internal long T1 { get; set; }

        internal long T2 { get; set; }

        internal long T3 { get; set; }

        internal long T4 { get; set; }

        internal long T5 { get; set; }

        internal bool SkippedClearNumbering { get; set; }

        internal int TotalFiles { get; set; }

        /// <summary>运行开始时刻，对应历史 <c>startTime</c>（在计时与取消标记复位处取一次）。</summary>
        internal DateTime StartTime { get; set; }

        /// <summary>
        /// 冻结计时：停掉整次运行秒表，并按历史口径给从未落值的分段耗时补写「当前阶段耗时」
        /// （接续模式从来不填 T4/T5，每次都得补；普通模式已填则不动）。幂等：重复调用不会让已冻结的读数继续走。
        /// </summary>
        internal void Freeze()
        {
            if (_frozen)
            {
                return;
            }

            _frozen = true;
            if (Total.IsRunning)
            {
                Total.Stop();
            }

            if (T4 == 0)
            {
                T4 = Stage.ElapsedMilliseconds;
            }

            if (T5 == 0)
            {
                T5 = Stage.ElapsedMilliseconds;
            }
        }

        /// <summary>
        /// 整次运行秒数的纯读取，<b>不停表</b>；停表唯一由 <see cref="Freeze"/> 负责，两条链的停表点是历史差异：
        /// 普通链在呈现段先调 <see cref="Freeze"/>（基线 <c>:399</c> 停、<c>:400</c> 读）→ total_seconds <b>不含</b>对话框停留时间；
        /// 接续链不碰总表，停表落在收尾，与基线 finally（<c>:502-504</c>，在呈现之后）同位 → <b>含</b>该时间。
        /// </summary>
        internal double ElapsedTotalSeconds
        {
            get { return Total.Elapsed.TotalSeconds; }
        }
    }
}
