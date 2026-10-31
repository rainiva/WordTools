using System;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Forms;

namespace WordTools
{
    public class RibbonController
    {
        private Office.IRibbonUI _ribbonUI;
        private readonly INotificationService _notification = new MessageBoxNotificationService();

        public void OnRibbonLoad(Office.IRibbonUI ribbonUI)
        {
            _ribbonUI = ribbonUI;
        }

        public void InvalidateRibbon()
        {
            _ribbonUI?.Invalidate();
        }

        public bool GetDetailedLoggingPressed(Office.IRibbonControl control)
        {
            return WordToolsRuntime.Logging.DetailedEnabled;
        }

        public bool GetBenchmarkLoggingPressed(Office.IRibbonControl control)
        {
            return WordToolsRuntime.Logging.GetEffectiveState().BenchmarkLoggingEnabled;
        }

        public bool GetBenchmarkLoggingEnabled(Office.IRibbonControl control)
        {
            return WordToolsRuntime.Logging.ShouldWriteBenchmarkLog();
        }

        public void OnShowLoggingSettingsSummary(Office.IRibbonControl control)
        {
            var state = WordToolsRuntime.Logging.GetEffectiveState();

            string message =
                "当前日志设置：\n\n" +
                "详细日志：" + (state.DetailedLoggingEnabled ? "已开启" : "已关闭") + "\n" +
                "性能基准 CSV：" + (state.BenchmarkLoggingEnabled ? "已开启" : "已关闭") + "\n\n" +
                "提示：点击右侧下拉箭头可以直接调整这两项设置。";

            _notification.ShowInformation(message, "日志设置");
        }

        public void OnInsertPhotosClick(Word.Application application)
        {
            new InsertPhotosOrchestrator(application).ShowFormAndExecuteIfConfirmed();
        }

        public void OnRefreshNumberingClick(Word.Application application)
        {
            OnRefreshNumberingClick(application, true);
        }

        internal void OnRefreshNumberingClick(Word.Application application, bool promptForScope)
        {
            var appContext = new WordApplicationContext(application);
            Func<int, int?> selectStart = promptForScope
                ? (Func<int, int?>)(row => NumberingRefreshScopeDialog.ChooseStartRow(row, new IntPtr(application.ActiveWindow.Hwnd)))
                : null;
            var numberingRefreshService = new NumberingRefreshService(appContext, _notification, selectStart);
            numberingRefreshService.RefreshFromCurrentSelection();
        }

        public void OnToggleDetailedLogging(Office.IRibbonControl control, bool pressed)
        {
            WordToolsRuntime.Logging.ToggleDetailed(pressed);
            InvalidateRibbon();
        }

        public void OnToggleBenchmarkLogging(Office.IRibbonControl control, bool pressed)
        {
            WordToolsRuntime.Logging.ToggleBenchmark(pressed);
            InvalidateRibbon();
        }

        public void OnAboutClick(Office.IRibbonControl control)
        {
            _notification.ShowInformation(AppVersionInfo.AboutMessage, "关于");
        }
    }
}
