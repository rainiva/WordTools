using System;
using System.Runtime.InteropServices;
using System.Threading;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;

namespace WordTools.Services
{
    /// <summary>
    /// Ribbon「刷新编号」操作的编排服务。
    /// </summary>
    public sealed class NumberingRefreshService
    {
        private readonly IWordApplicationContext _appContext;
        private readonly INotificationService _notification;
        private readonly Func<int, int?> _selectStartRow;

        public NumberingRefreshService(IWordApplicationContext appContext, INotificationService notification)
            : this(appContext, notification, null)
        {
        }

        /// <param name="selectStartRow">选择已捕获的光标起点或第 1 行；null 结果表示取消。省略委托时保持自动化入口的既有范围。</param>
        internal NumberingRefreshService(IWordApplicationContext appContext, INotificationService notification,
            Func<int, int?> selectStartRow)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _notification = notification ?? throw new ArgumentNullException(nameof(notification));
            _selectStartRow = selectStartRow;
        }

        public void RefreshFromCurrentSelection()
        {
            using (var operation = WordOperationGate.TryEnter((object)_appContext.Application ?? _appContext))
            {
                if (operation == null)
                {
                    _notification.ShowWarning("当前 Word 操作尚未结束，请等待完成后再执行。", "提示");
                    return;
                }
                RefreshOwnedSelection();
            }
        }

        private void RefreshOwnedSelection()
        {
            try
            {
                var application = _appContext.Application;
                if (application == null || !TryGetActiveDocument(application, out var activeDocument) || activeDocument == null)
                {
                    _notification.ShowWarning("请先打开一个 Word 文档", "提示");
                    return;
                }

                var doc = activeDocument;
                var selection = application.Selection;

                if (!TableSelectionReader.IsSelectionInTable(selection))
                {
                    _notification.ShowWarning("请先将光标放在需要刷新编号的表格中", "提示");
                    return;
                }

                var tbl = TableSelectionReader.GetCurrentTable(selection);
                if (tbl == null)
                {
                    _notification.ShowError("无法获取当前表格", "错误");
                    return;
                }

                // 文档、表格和行号作为一次命令捕获，消息泵之后绝不再次取当前 Selection。
                int scanStartRow = Math.Max(1, selection.Range.Cells[1].RowIndex - 1);
                if (_selectStartRow != null)
                {
                    // 对话框可能泵送消息；先固定目标，取消时还未开始撤销记录或文档写入。
                    int? selectedStart = _selectStartRow(scanStartRow);
                    if (!selectedStart.HasValue) return;
                    if (selectedStart.Value != 1 && selectedStart.Value != scanStartRow)
                        throw new InvalidOperationException("无效的编号刷新范围");
                    scanStartRow = selectedStart.Value;
                }
                _appContext.SetStatusBar("正在刷新编号...");
                _appContext.DoEvents();

                if (!WordTools.Interop.WordDocumentIdentity.IsSame(doc, application.ActiveDocument))
                {
                    _appContext.SetStatusBar("");
                    _notification.ShowWarning("活动文档已改变，请返回目标文档后重新刷新编号。", "提示");
                    return;
                }
                var undoContext = new WordUndoRecordContext(application, doc);
                var result = NumberingUndoRunner.RunRefreshWithResult(
                    undoContext,
                    (Func<NumberingOperationResult>)(() =>
                        TableNumberingService.RefreshTableNumberingWithResult(tbl, doc, 2, status =>
                    {
                        try
                        {
                            _appContext.SetStatusBar(status);
                            _appContext.DoEvents();
                            if (!WordTools.Interop.WordDocumentIdentity.IsSame(doc, application.ActiveDocument))
                                throw new InvalidOperationException("活动文档已改变，已停止编号操作");
                        }
                        catch (COMException)
                        {
                            // Word 可能处于繁忙或关闭状态，忽略状态栏更新失败
                        }
                    }, scanStartRow)));

                try
                {
                    if (doc.ActiveWindow.View.ShowFieldCodes)
                    {
                        doc.ActiveWindow.View.ShowFieldCodes = false;
                    }
                }
                catch (COMException)
                {
                    // 视图对象可能暂时不可用，不影响编号结果
                }

                _appContext.SetStatusBar("");
                WaitForUiSettle();
                NumberingResultNotifier.Show(
                    _notification,
                    result);
            }
            catch (Exception ex)
            {
                _notification.ShowError(string.Format("刷新编号失败: {0}", ex.Message), "错误");
            }
        }

        private static bool TryGetActiveDocument(Microsoft.Office.Interop.Word.Application application, out Microsoft.Office.Interop.Word.Document document)
        {
            document = null;
            if (application == null)
            {
                return false;
            }

            try
            {
                document = application.ActiveDocument;
                return document != null;
            }
            catch (COMException)
            {
                return false;
            }
        }

        private void WaitForUiSettle()
        {
            var t = new Thread(() => Thread.Sleep(300));
            t.Start();
            while (t.IsAlive)
            {
                _appContext.DoEvents();
                Thread.Sleep(10);
            }
        }
    }
}
