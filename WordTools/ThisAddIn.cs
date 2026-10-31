using System;
using System.IO;
using System.Reflection;
using Word = Microsoft.Office.Interop.Word;
using Extensibility;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using WordTools.Services;
using WordTools.Interop;

namespace WordTools
{
    [ComVisible(true)]
    [Guid("A1B2C3D4-E5F6-7890-ABCD-EF1234567890")]
    [ProgId("WordTools.ThisAddIn")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public partial class ThisAddIn : IDTExtensibility2, Office.IRibbonExtensibility, IRequestComAddInAutomationService
    {
        private Office.IRibbonUI ribbonUI;
        private readonly RibbonController _ribbonController = new RibbonController();
        private static readonly string _ribbonXml = LoadRibbonXml();

        /// <summary>
        /// 从嵌入资源中加载并缓存 Ribbon XML
        /// </summary>
        private static string LoadRibbonXml()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare("WordTools.Ribbon.xml", resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (var stream = asm.GetManifestResourceStream(resourceNames[i]))
                    using (var reader = new StreamReader(stream))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            return null;
        }

        /// <summary>
        /// COM 类必须有无参数构造函数
        /// </summary>
        public ThisAddIn()
        {
        }
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        #region IDTExtensibility2 Members

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref System.Array custom)
        {
            var connected = (Word.Application)Application;
            if (connected == null) throw new ArgumentNullException(nameof(Application));
            DetachApplication();
            this.Application = connected;

            // 关闭窗口未必结束 WINWORD；打开/新建文档是用户可见的新会话边界。
            // 不订阅 DocumentChange：切换现有文档或取消关闭不应清空刚选的布局。
            WordToolsRuntime.ResetInsertPhotosSession();
            this.Application.DocumentOpen += OnDocumentOpened;
            ((Word.ApplicationEvents4_Event)this.Application).NewDocument += OnDocumentOpened;

            if (AddInInst is Office.COMAddIn comAddIn)
            {
                comAddIn.Object = this;
            }

            if (ConnectMode == ext_ConnectMode.ext_cm_Startup || ConnectMode == ext_ConnectMode.ext_cm_External)
            {
                ThisAddIn_Startup(this, EventArgs.Empty);
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref System.Array custom)
        {
            DetachApplication();
            ribbonUI = null;
            _ribbonController.OnRibbonLoad(null);
            ThisAddIn_Shutdown(this, EventArgs.Empty);
        }

        private void DetachApplication()
        {
            var previous = this.Application;
            this.Application = null;
            if (previous == null) return;
            // 宿主退出时 RCW 可能已经不可调用；释放本地所有权不依赖事件解绑成功。
            try { previous.DocumentOpen -= OnDocumentOpened; }
            catch (COMException) { }
            try { ((Word.ApplicationEvents4_Event)previous).NewDocument -= OnDocumentOpened; }
            catch (COMException) { }
        }

        private void OnDocumentOpened(Word.Document document)
        {
            WordToolsRuntime.ResetInsertPhotosSession();
        }

        public void OnAddInsUpdate(ref System.Array custom)
        {
        }

        public void OnStartupComplete(ref System.Array custom)
        {
        }

        public void OnBeginShutdown(ref System.Array custom)
        {
        }

        #endregion

        #region IRibbonExtensibility Members

        public string GetCustomUI(string RibbonID)
        {
            return _ribbonXml;
        }

        #endregion

        public object GetComAddInAutomationService()
        {
            return this;
        }

        #region Ribbon 回调方法 - 直接在此类中实现

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbonUI = ribbonUI;
            _ribbonController.OnRibbonLoad(ribbonUI);
        }

        public void InvalidateRibbon()
        {
            _ribbonController.InvalidateRibbon();
        }

        public bool GetDetailedLoggingPressed(Office.IRibbonControl control)
        {
            return _ribbonController.GetDetailedLoggingPressed(control);
        }

        public bool GetBenchmarkLoggingPressed(Office.IRibbonControl control)
        {
            return _ribbonController.GetBenchmarkLoggingPressed(control);
        }

        public bool GetBenchmarkLoggingEnabled(Office.IRibbonControl control)
        {
            return _ribbonController.GetBenchmarkLoggingEnabled(control);
        }

        #region 按钮点击回调

        /// <summary>
        /// 批量插图按钮点击
        /// </summary>
        public void OnInsertPhotosClick(Office.IRibbonControl control)
        {
            _ribbonController.OnInsertPhotosClick(Application);
        }

        public void Automation_ExecuteFromConfig()
        {
            new InsertPhotosOrchestrator(Application).ExecuteFromAutomationConfig();
        }

        /// <summary>返回当前操作的正式 JSON 回执，保留旧 COM 方法的签名与调用兼容性。</summary>
        public string Automation_ExecuteFromConfigWithResult()
        {
            return new InsertPhotosOrchestrator(Application).ExecuteFromAutomationConfigWithResult().ToJson();
        }

        /// <summary>
        /// UI 自动化入口：等价于 Ribbon「批量插图」，需 WORDTOOLS_UI_AUTOMATION=1。
        /// </summary>
        public void Automation_ShowInsertPhotosForm()
        {
            InsertPhotosAutomationGate.EnsureEnabled();
            new InsertPhotosOrchestrator(Application).ShowFormAndExecuteIfConfirmed();
        }

        /// <summary>
        /// 编号自动化入口：沿用光标范围和同一执行流程，不弹交互选择框；需 WORDTOOLS_NUMBERING_AUTOMATION=1。
        /// </summary>
        public void Automation_RefreshNumbering()
        {
            NumberingAutomationGate.EnsureEnabled();
            _ribbonController.OnRefreshNumberingClick(Application, false);
        }

        /// <summary>
        /// Ribbon 自动化：切换日志开关（与 checkbox onAction 相同路径），需 WORDTOOLS_RIBBON_AUTOMATION=1。
        /// </summary>
        public void Automation_ApplyLoggingSettings(bool detailedLogging, bool benchmarkLogging)
        {
            RibbonAutomationGate.EnsureEnabled();
            _ribbonController.OnToggleDetailedLogging(null, detailedLogging);
            _ribbonController.OnToggleBenchmarkLogging(null, benchmarkLogging);
        }

        /// <summary>
        /// Ribbon 自动化：读取当前日志注册表值 JSON。
        /// </summary>
        public string Automation_ReadLoggingSettingsJson()
        {
            RibbonAutomationGate.EnsureEnabled();
            return "{\"detailed_logging\":" + (WordToolsRuntime.Logging.DetailedEnabled ? "true" : "false")
                + ",\"benchmark_logging\":" + (WordToolsRuntime.Logging.BenchmarkEnabled ? "true" : "false") + "}";
        }

        /// <summary>
        /// Ribbon 自动化：返回关于对话框文本（不弹窗），需 WORDTOOLS_RIBBON_AUTOMATION=1。
        /// </summary>
        public string Automation_GetAboutMessage()
        {
            RibbonAutomationGate.EnsureEnabled();
            return AppVersionInfo.AboutMessage;
        }

        /// <summary>
        /// UI 自动化：读取当前文档上下文下 InsertPhotosForm 加载后的配置回显（不弹窗）。
        /// </summary>
        public string Automation_ReadInsertPhotosFormState()
        {
            InsertPhotosAutomationGate.EnsureEnabled();
            using (var form = new Forms.InsertPhotosForm(Application))
            {
                return form.BuildAutomationStateJson();
            }
        }

        public void OnShowLoggingSettingsSummary(Office.IRibbonControl control)
        {
            _ribbonController.OnShowLoggingSettingsSummary(control);
        }

        public void OnToggleDetailedLogging(Office.IRibbonControl control, bool pressed)
        {
            _ribbonController.OnToggleDetailedLogging(control, pressed);
        }

        public void OnToggleBenchmarkLogging(Office.IRibbonControl control, bool pressed)
        {
            _ribbonController.OnToggleBenchmarkLogging(control, pressed);
        }

        /// <summary>
        /// 关于按钮点击
        /// </summary>
        public void OnAboutClick(Office.IRibbonControl control)
        {
            _ribbonController.OnAboutClick(control);
        }

        /// <summary>
        /// 刷新编号按钮点击
        /// </summary>
        public void OnRefreshNumberingClick(Office.IRibbonControl control)
        {
            _ribbonController.OnRefreshNumberingClick(Application);
        }

        #endregion

        #endregion
    }
}
