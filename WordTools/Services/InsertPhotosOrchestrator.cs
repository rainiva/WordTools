using System;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图流程编排：窗体收集参数 → 延迟调度 → ProgressService 执行。
    /// </summary>
    public sealed class InsertPhotosOrchestrator
    {
        private readonly Word.Application _application;
        private readonly INotificationService _notification;
        private readonly IInsertPhotosRequestDialog _requestDialog;

        public InsertPhotosOrchestrator(Word.Application application, INotificationService notification = null)
            : this(application, notification, new InsertPhotosRequestDialogAdapter())
        {
        }

        public InsertPhotosOrchestrator(Word.Application application, INotificationService notification, IInsertPhotosRequestDialog requestDialog)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
            _notification = notification ?? new MessageBoxNotificationService();
            _requestDialog = requestDialog ?? throw new ArgumentNullException(nameof(requestDialog));
        }

        public void ExecuteFromAutomationConfig()
        {
            InsertPhotosAutomationGate.EnsureEnabled();
            if (!InsertPhotosAutomationGate.TryBuildRequest(out var request))
            {
                throw new InvalidOperationException(
                    "Unable to build insert request from automation config.");
            }

            var totalFiles = request.Mode == InsertPhotosRequestMode.Folder
                ? FileService.CountTotalImageFiles(
                    request.FolderPath,
                    request.IncludeRootImages,
                    request.IncludeSubFolderImages)
                : (request.SelectedFiles?.Length ?? 0);

            var services = InsertPhotosExecutionServices.CreateHeadless(totalFiles);
            Execute(request, services);
        }

        public void ShowFormAndExecuteIfConfirmed()
        {
            try
            {
                InsertPhotosRequest pendingRequest = _requestDialog.Show(_application, _notification);

                if (pendingRequest != null)
                {
                    if (InsertPhotosAutomationGate.IsEnabled)
                    {
                        Execute(pendingRequest);
                    }
                    else
                    {
                        ExecuteDeferred(pendingRequest);
                    }
                }
            }
            catch (Exception ex)
            {
                _notification.ShowError("打开窗体失败: " + ex.Message, "错误");
            }
        }

        public void Execute(InsertPhotosRequest request)
        {
            Execute(request, null);
        }

        public void Execute(InsertPhotosRequest request, InsertPhotosExecutionServices services)
        {
            if (request == null)
            {
                return;
            }

            var appContext = new WordApplicationContext(_application);

            int totalFiles = request.Mode == InsertPhotosRequestMode.Folder
                ? FileService.CountTotalImageFiles(
                    request.FolderPath,
                    request.IncludeRootImages,
                    request.IncludeSubFolderImages)
                : (request.SelectedFiles?.Length ?? 0);

            services = services ?? CreateDefaultServices(totalFiles);

            var progressService = new ProgressService(
                appContext,
                services.ProgressReporter,
                services.FailureDetailsPresenter,
                services.NotificationService,
                services.RiskConfirmationService,
                services.ExecutionPolicy,
                services.AuditSink,
                services.CancellationSignal);

            progressService.Run(BuildBatchInsertRequest(request));
        }

        /// <summary>
        /// UI → domain 的唯一一次映射。下游只消费 <see cref="BatchInsertRequest"/> /
        /// <see cref="BatchInsertOptions"/>，不得重新解释描述模式或补默认值。
        /// </summary>
        internal static BatchInsertRequest BuildBatchInsertRequest(InsertPhotosRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            var options = BatchInsertOptions.Create(
                request.ImagesPerRow,
                request.ContinueFromCursor,
                request.MinHeight,
                ResolveDescriptionMode(request),
                request.RemoveFilenameNumberPrefix,
                request.NeedAutoNumbering,
                request.UseNativeNumbering,
                request.NumberAlignment,
                request.NumberPosition);

            return request.Mode == InsertPhotosRequestMode.Folder
                ? BatchInsertPreflight.CreateFolderRequest(
                    request.FolderPath,
                    request.IncludeRootImages,
                    request.IncludeSubFolderImages,
                    options)
                : BatchInsertPreflight.CreateSelectedRequest(request.SelectedFiles, options);
        }

        /// <summary>
        /// 窗体上描述来源是互斥单选，因此三个历史布尔可以无损折叠为单一模式。
        /// </summary>
        private static BatchDescriptionMode ResolveDescriptionMode(InsertPhotosRequest request)
        {
            if (request.UseFileNameAsDescription)
            {
                return BatchDescriptionMode.FileName;
            }

            if (request.UseFolderNameAsDescription)
            {
                return BatchDescriptionMode.FolderName;
            }

            return request.NeedDescription
                ? BatchDescriptionMode.Manual
                : BatchDescriptionMode.None;
        }

        public void ExecuteDeferred(InsertPhotosRequest request)
        {
            if (request == null)
            {
                return;
            }

            // 使用一次性 Timer 在消息循环的下一周期调度插入操作。
            // 这样可以确保模态对话框已完全关闭，避免在对话框句柄仍有效时操作 Word。
            var timer = new Timer { Interval = 1 };
            timer.Tick += (sender, e) =>
            {
                timer.Stop();
                timer.Dispose();

                try
                {
                    Execute(request);
                }
                catch (Exception ex)
                {
                    _notification.ShowError("批量插图失败: " + ex.Message, "错误");
                }
            };

            timer.Start();
        }

        private InsertPhotosExecutionServices CreateDefaultServices(int totalFiles)
        {
            var progressReporter = new ProgressFormAdapter(totalFiles);
            if (InsertPhotosAutomationGate.IsEnabled
                && string.Equals(
                    InsertPhotosAutomationGate.GetCaseId(),
                    "AC-UI-CANCEL",
                    StringComparison.OrdinalIgnoreCase))
            {
                progressReporter.CancelAfterUpdateCount = 2;
            }

            return new InsertPhotosExecutionServices
            {
                ProgressReporter = progressReporter,
                NotificationService = _notification,
                FailureDetailsPresenter = new FailureDetailsFormAdapter(),
                CancellationSignal = new PhysicalEscapeCancellationSignal(),
                // 生产默认使用真正的确认对话框：服务缺失时批量执行会直接拒绝高风险计划。
                RiskConfirmationService = new BatchInsertRiskConfirmationDialogAdapter()
            };
        }
    }
}
