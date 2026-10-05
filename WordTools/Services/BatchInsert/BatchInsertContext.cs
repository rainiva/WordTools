using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;

namespace WordTools.Services
{
    internal sealed class BatchInsertContext
    {
        public BatchInsertContext(
            BatchInsertRequest request,
            Table table,
            Document document,
            string runMode,
            string sourcePath,
            int totalFiles,
            DateTime startTime,
            ImageInsertionBatchContext batchContext,
            NumberingUndoSession numberingUndoSession,
            NumberingOperationResult numberingResult,
            InsertionPerformanceDiagnostics diagnostics,
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            EscapeKeyMonitor escapeMonitor,
            int initialNumber = 1,
            string initialNumberSource = null)
        {
            Request = request ?? throw new ArgumentNullException(nameof(request));
            Table = table ?? throw new ArgumentNullException(nameof(table));
            Document = document;
            RunMode = runMode ?? string.Empty;
            SourcePath = sourcePath ?? string.Empty;
            TotalFiles = totalFiles;
            StartTime = startTime;
            BatchContext = batchContext ?? throw new ArgumentNullException(nameof(batchContext));
            NumberingUndoSession = numberingUndoSession;
            NumberingResult = numberingResult ?? throw new ArgumentNullException(nameof(numberingResult));
            Diagnostics = diagnostics ?? throw new ArgumentNullException(nameof(diagnostics));
            AppContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            ProgressReporter = progressReporter;
            EscapeMonitor = escapeMonitor ?? throw new ArgumentNullException(nameof(escapeMonitor));
            FailedFiles = new List<(string fileName, string errorReason)>();
            MergedCellRows = new List<int>();
            OverwriteWarnings = new List<string>();
            InitialNumber = initialNumber;
            InitialNumberSource = initialNumberSource ?? string.Empty;
            CurrentNumber = initialNumber;
        }

        public BatchInsertRequest Request { get; }
        public Table Table { get; }
        public Document Document { get; }

        /// <summary>
        /// 本次运行解析一次并复核过的目标快照。
        /// Executor 只允许使用它，不得再读取 <c>Application.Selection</c>。
        /// </summary>
        public BatchInsertTarget Target { get; set; }

        /// <summary>
        /// 本次运行的操作级恢复会话。生产批插始终建立该边界，使结构、图片、描述和编号
        /// 形成一个 Word 撤销记录；普通模式取消仍通过 PreserveCompleted 保留已完成项。
        /// </summary>
        public BatchInsertRecoverySession RecoverySession { get; set; }

        /// <summary>
        /// 写前捕获的可信普通行列形。
        ///
        /// 行供给（普通模式的行扩展、接续模式的新行插入）在新增行列形异常时只允许以它为准恢复；
        /// 为 null 表示没有可信模板，此时不得插行。
        /// </summary>
        public TableColumnShapeSnapshot ColumnShape { get; set; }

        /// <summary>
        /// 本次运行对「操作自有新增行」的列形处置，取值见 <see cref="BatchInsertNewRowShape"/>。
        /// 由真正插行的执行器写入，协调器只负责带进审计结论。
        /// </summary>
        public string NewRowShape { get; set; } = BatchInsertNewRowShape.NotNeeded;

        /// <summary>
        /// 本次运行实际插入的「操作自有新行」数（<c>TryInsertRowsWithShape</c> 的
        /// <c>OwnedRowIndices</c> 累加）。失败回滚不重置该计数；读取方必须结合
        /// benchmark 状态列把回滚/失败样本排除在性能统计之外。
        /// </summary>
        public int InsertedOwnedRowCount { get; set; }

        public HashSet<int> OwnedRowIndices { get; } = new HashSet<int>();
        public BatchInsertImageExecution ImageExecution { get; } = new BatchInsertImageExecution();
        public BatchInsertNumberingBoundary NumberingBoundary { get; set; }
        public BatchInsertContinuationExecutor.Preparation ContinuationPreparation { get; set; }
        internal IBatchInsertWriteMarker WriteMarker { get; set; }

        /// <summary>Called only at an impending Word mutation after its fallible ownership/receiver reads.</summary>
        internal void RecordWrite() => WriteMarker?.RecordWrite();

        internal void AttachWriteMarker(IBatchInsertWriteMarker marker)
        {
            WriteMarker = marker;
            BatchContext.BeforeMutation = RecordWrite;
        }

        /// <summary>其中处置为 <c>NormalizedOwnedRow</c>（Split 恢复）的行数。</summary>
        public int NormalizedOwnedRowCount { get; set; }
        public string RunMode { get; }
        public string SourcePath { get; }
        public int TotalFiles { get; }
        public DateTime StartTime { get; }
        public ImageInsertionBatchContext BatchContext { get; }
        public NumberingUndoSession NumberingUndoSession { get; }
        public NumberingOperationResult NumberingResult { get; }
        public InsertionPerformanceDiagnostics Diagnostics { get; }
        public IWordApplicationContext AppContext { get; }
        public IProgressReporter ProgressReporter { get; }
        public EscapeKeyMonitor EscapeMonitor { get; }
        public List<(string fileName, string errorReason)> FailedFiles { get; }
        public List<int> MergedCellRows { get; }
        public List<string> OverwriteWarnings { get; }
        public WdParagraphAlignment NumberAlignment { get; set; }
        public int RowIndex { get; set; }
        public int InitialNumber { get; }
        public string InitialNumberSource { get; }
        public int CurrentNumber { get; set; }
        public bool IsFirstSeqField { get; set; }
        public int ProcessedCount { get; set; }
        public int SuccessCount { get; set; }
        public int FailCount { get; set; }
        public int StatusBarUpdateInterval { get; set; } = 1;
        public int MemoryCleanInterval { get; set; } = 50;
        public int FullGcInterval { get; set; }
        public bool SkippedClearNumbering { get; set; }
    }
}
