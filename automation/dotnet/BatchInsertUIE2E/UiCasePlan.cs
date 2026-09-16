using System;

using System.Collections.Generic;

using System.IO;

using System.Linq;



namespace BatchInsertUIE2E

{

    internal enum UiFormAction

    {

        SelectFiles,

        InsertFromFolder,

    }



    internal sealed class UiCasePlan

    {

        private static readonly HashSet<string> ImageExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)

        {

            ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp",

        };



        public string CaseId { get; private set; }

        public UiFormAction FormAction { get; private set; }

        public int ExpectedImageCount { get; private set; }

        public TimeSpan CompletionTimeout { get; private set; }

        public bool ExpectZeroImages { get; private set; }

        public bool ClickProgressCancel { get; private set; }

        public bool RequiresLargeBatchConfirm { get; private set; }

        /// <summary>
        /// 真实 FlaUI 用例：本次执行会触发高风险结构确认对话框，
        /// 由测试侧在对话框期间接管交互（此时插件占着 Word 的 UI 线程）。
        /// </summary>
        public bool HandleRiskConfirmation { get; private set; }

        /// <summary>确认框需要失焦保持的时长；Zero 表示不做失焦验证。</summary>
        public TimeSpan RiskBlurDuration { get; private set; }

        /// <summary>
        /// 列数不匹配终止提示用例：点击执行后只应出现不可继续的人话提示，
        /// 没有继续按钮、没有风险确认框、没有强制 3 秒等待，文档指纹不变。
        /// </summary>
        public bool ExpectColumnMismatchPrompt { get; private set; }

        /// <summary>合并尾行后的新增行用例：收尾时逐行核对新增行列形与既有行保留。</summary>
        public bool ExpectNewRowShape { get; private set; }

        /// <summary>期望的最终行数；设置后跳过模板清单的最小行数检查。</summary>
        public int? ExpectedFinalRowCount { get; private set; }

        /// <summary>夹具会重建表格（行列数与模板清单无关）时跳过清单最小行数检查。</summary>
        public bool IgnoreManifestRowCount { get; private set; }

        public string[] SubfolderTitleHints { get; private set; } = Array.Empty<string>();



        public static UiCasePlan Resolve(string caseId, string imageRoot, string repoRoot = null)

        {

            if (string.IsNullOrWhiteSpace(caseId))

            {

                throw new ArgumentException("caseId is required", nameof(caseId));

            }



            if (string.IsNullOrWhiteSpace(imageRoot) || !Directory.Exists(imageRoot))

            {

                throw new DirectoryNotFoundException("ImageRoot folder not found: " + imageRoot);

            }



            var images = EnumerateImages(imageRoot).ToArray();

            var rootImages = EnumerateImages(imageRoot, SearchOption.TopDirectoryOnly).ToArray();

            var subfolderHints = ListSubfolderNames(imageRoot);

            var subOnlyCount = images.Length - rootImages.Length;



            switch (caseId.ToUpperInvariant())

            {

                case "AC-UI-B01":
                case "AC-UI-B02":
                    if (images.Length < 1)
                    {
                        throw new InvalidOperationException(caseId + " requires at least 1 image.");
                    }

                    return BuildSelected(caseId, new[] { images[0] }, 0, TimeSpan.FromMinutes(2), expectZeroImages: true);

                case "AC-UI-CANCEL":

                    // 取消用例必须让进度窗口「看得见、点得到」：4 张图片的批次在
                    // FlaUI 轮询到窗口之前就已经跑完（实测 3/3 失败、cancel_requested 缺失）。
                    // 因此改成 24 张的批次（表格 12 行 × 2 列），并允许任意「部分完成」结果。
                    if (images.Length < 12)

                    {

                        throw new InvalidOperationException("AC-UI-CANCEL requires at least 12 images.");

                    }



                    return BuildSelected(

                        caseId,

                        images.Take(24).ToArray(),

                        24,

                        TimeSpan.FromMinutes(6),

                        clickProgressCancel: true);

                case "AC-CFG-01":
                    return BuildFolder(
                        caseId,
                        imageRoot,
                        rootImages.Length,
                        TimeSpan.FromMinutes(3),
                        false,
                        subfolderHints,
                        expectZeroImages: false);

                case "AC-UI-B03":

                    if (images.Length < 4)

                    {

                        throw new InvalidOperationException("AC-UI-B03 requires at least 4 images.");

                    }



                    return BuildSelected(caseId, images.Take(4).ToArray(), 4, TimeSpan.FromMinutes(4));



                case "AC-RIBBON-B03":

                    if (images.Length < 4)

                    {

                        throw new InvalidOperationException("AC-RIBBON-B03 requires at least 4 images.");

                    }



                    return BuildSelected(caseId, images.Take(4).ToArray(), 4, TimeSpan.FromMinutes(4));



                case "AC-UI-B04":

                    return BuildFolder(caseId, imageRoot, images.Length, TimeSpan.FromMinutes(25), images.Length > 20, subfolderHints);



                case "AC-UI-B05":

                    return BuildSelected(caseId, new[] { images[0] }, 1, TimeSpan.FromMinutes(2));



                case "AC-UI-B07":

                    return BuildFolder(

                        caseId,

                        imageRoot,

                        rootImages.Length,

                        TimeSpan.FromMinutes(3),

                        false,

                        subfolderHints,

                        expectZeroImages: rootImages.Length == 0);



                case "AC-UI-B08":

                    if (subOnlyCount <= 0)

                    {

                        throw new InvalidOperationException("AC-UI-B08 requires subfolder images under ImageRoot.");

                    }



                    return BuildFolder(caseId, imageRoot, subOnlyCount, TimeSpan.FromMinutes(25), subOnlyCount > 20, subfolderHints);



                case "AC-UI-B09":

                case "AC-UI-B10":

                case "AC-UI-B12":

                case "AC-UI-B14":

                    if (images.Length < 4)

                    {

                        throw new InvalidOperationException(caseId + " requires at least 4 images.");

                    }



                    return BuildSelected(caseId, images.Take(4).ToArray(), 4, TimeSpan.FromMinutes(4));



                case "AC-UI-B11":

                    return BuildFolder(caseId, imageRoot, images.Length, TimeSpan.FromMinutes(25), images.Length > 20, subfolderHints);



                case "AC-UI-B15":

                    if (images.Length < 4)

                    {

                        throw new InvalidOperationException("AC-UI-B15 requires at least 4 images.");

                    }



                    return BuildSelected(caseId, images.Take(4).ToArray(), 4, TimeSpan.FromMinutes(4));



                case "AC-UI-CONT-2":

                    if (rootImages.Length < 2)

                    {

                        throw new InvalidOperationException("AC-UI-CONT-2 requires at least 2 root images.");

                    }



                    // 第 1 列预置 1 张图片，光标停在第 2 列：2 张图片按每行 2 张接续时
                    // 首行只能放 1 张，必然触发中间插行，从而弹出高风险确认。
                    return BuildSelected(

                        caseId,

                        rootImages.Take(2).ToArray(),

                        3, // 预置 1 张 + 本次插入 2 张

                        TimeSpan.FromMinutes(6),

                        handleRiskConfirmation: true,

                        riskBlurDuration: TimeSpan.FromSeconds(4));



                // AC-UI-COLUMN-EXPAND 于 2026-09-16 删除：它验证的是「确认后自动扩列」，
                // 而该能力已整体移除。列数校验的 UI 终止提示由 AC-UI-COLUMN-MISMATCH 覆盖。
                case "AC-UI-COLUMN-MISMATCH":
                    if (images.Length < 1)
                    {
                        throw new InvalidOperationException("AC-UI-COLUMN-MISMATCH requires at least 1 image.");
                    }

                    // 2 列模板表 + 每行 4 张（生产预设）：写前终止，只弹人话提示。
                    // 零图片是期望结果；终止提示的断言在 FinalizeUiPayload 的专属分支。
                    return BuildSelected(
                        caseId,
                        new[] { images[0] },
                        0,
                        TimeSpan.FromMinutes(2),
                        expectZeroImages: true,
                        expectColumnMismatchPrompt: true);

                case "AC-UI-NEW-ROW-AFTER-MERGED":
                    if (images.Length < 5)
                    {
                        throw new InvalidOperationException("AC-UI-NEW-ROW-AFTER-MERGED requires at least 5 images.");
                    }

                    // 普通 4 列模板行（第 1 格预置 1 张）+ 合并尾行，接续放 5 张：
                    // 首行余 3 格，余 2 张触发新增图片行与描述行，必弹高风险确认。
                    return BuildSelected(
                        caseId,
                        images.Take(5).ToArray(),
                        6, // 预置 1 张 + 本次插入 5 张
                        TimeSpan.FromMinutes(6),
                        handleRiskConfirmation: true,
                        riskBlurDuration: TimeSpan.FromSeconds(4),
                        expectNewRowShape: true,
                        expectedFinalRowCount: 5);

                default:

                    throw new NotSupportedException("Unsupported UI case: " + caseId);

            }

        }



        private static UiCasePlan BuildSelected(
            string caseId,
            string[] selectedFiles,
            int expectedCount,
            TimeSpan timeout,
            bool expectZeroImages = false,
            bool clickProgressCancel = false,
            bool handleRiskConfirmation = false,
            TimeSpan? riskBlurDuration = null,
            bool expectColumnMismatchPrompt = false,
            bool expectNewRowShape = false,
            int? expectedFinalRowCount = null)

        {

            return new UiCasePlan

            {

                CaseId = caseId,

                FormAction = UiFormAction.SelectFiles,

                ExpectedImageCount = expectedCount,

                CompletionTimeout = timeout,

                ExpectZeroImages = expectZeroImages,

                ClickProgressCancel = clickProgressCancel,

                HandleRiskConfirmation = handleRiskConfirmation,

                RiskBlurDuration = riskBlurDuration ?? TimeSpan.Zero,

                ExpectColumnMismatchPrompt = expectColumnMismatchPrompt,

                ExpectNewRowShape = expectNewRowShape,

                ExpectedFinalRowCount = expectedFinalRowCount,

                IgnoreManifestRowCount = expectedFinalRowCount.HasValue,

                _selectedFiles = selectedFiles,

            };

        }



        private static UiCasePlan BuildFolder(

            string caseId,

            string folderPath,

            int expectedCount,

            TimeSpan timeout,

            bool requiresConfirm,

            string[] subfolderHints,

            bool expectZeroImages = false)

        {

            return new UiCasePlan

            {

                CaseId = caseId,

                FormAction = UiFormAction.InsertFromFolder,

                ExpectedImageCount = expectedCount,

                CompletionTimeout = timeout,

                RequiresLargeBatchConfirm = requiresConfirm,

                SubfolderTitleHints = subfolderHints ?? Array.Empty<string>(),

                ExpectZeroImages = expectZeroImages,

                _folderPath = Path.GetFullPath(folderPath),

            };

        }



        private static string[] ListSubfolderNames(string imageRoot)

        {

            return Directory

                .GetDirectories(imageRoot)

                .Select(Path.GetFileName)

                .Where(name => !string.IsNullOrWhiteSpace(name))

                .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)

                .ToArray();

        }



        private static IEnumerable<string> EnumerateImages(string root, SearchOption searchOption = SearchOption.AllDirectories)

        {

            if (!Directory.Exists(root))

            {

                return Enumerable.Empty<string>();

            }



            return Directory

                .EnumerateFiles(root, "*.*", searchOption)

                .Where(path => ImageExtensions.Contains(Path.GetExtension(path)))

                .OrderBy(path => path, StringComparer.OrdinalIgnoreCase);

        }



        private string[] _selectedFiles;

        private string _folderPath;



        public void ApplyAutomationEnvironment()

        {

            Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION", "1");

            Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_CASE_ID", CaseId);

            Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_SELECTED_FILES", null);

            Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_FOLDER_PATH", null);



            if (_selectedFiles != null && _selectedFiles.Length > 0)

            {

                Environment.SetEnvironmentVariable(

                    "WORDTOOLS_UI_AUTOMATION_SELECTED_FILES",

                    string.Join(";", _selectedFiles));

            }



            if (!string.IsNullOrWhiteSpace(_folderPath))

            {

                Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_FOLDER_PATH", _folderPath);

            }

        }



        public void WriteAutomationConfigFile(string configPath)
        {
            if (string.IsNullOrWhiteSpace(configPath))
            {
                return;
            }

            var parts = new List<string>
            {
                "\"case_id\":\"" + EscapeJson(CaseId) + "\"",
            };

            if (_selectedFiles != null && _selectedFiles.Length > 0)
            {
                parts.Add("\"selected_files\":\"" + EscapeJson(string.Join(";", _selectedFiles)) + "\"");
            }

            if (!string.IsNullOrWhiteSpace(_folderPath))
            {
                parts.Add("\"folder_path\":\"" + EscapeJson(_folderPath) + "\"");
            }

            File.WriteAllText(configPath, "{" + string.Join(",", parts) + "}");
        }

        private static string EscapeJson(string value)
        {
            return (value ?? string.Empty)
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"");
        }



        public void WritePlanMetadata(IDictionary<string, object> payload)

        {

            payload["expected_image_count"] = ExpectedImageCount;

            payload["form_action"] = FormAction.ToString();

            payload["image_root"] = _folderPath ?? Path.GetDirectoryName(_selectedFiles?[0]);

            payload["expect_zero_images"] = ExpectZeroImages;

            payload["click_progress_cancel"] = ClickProgressCancel;

            payload["requires_large_batch_confirm"] = RequiresLargeBatchConfirm;

            payload["subfolder_title_hints"] = SubfolderTitleHints;

            payload["handle_risk_confirmation"] = HandleRiskConfirmation;

            payload["risk_blur_ms_requested"] = (int)RiskBlurDuration.TotalMilliseconds;

            payload["expect_column_mismatch_prompt"] = ExpectColumnMismatchPrompt;

            payload["expect_new_row_shape"] = ExpectNewRowShape;

            if (ExpectedFinalRowCount.HasValue)

            {

                payload["expected_final_row_count"] = ExpectedFinalRowCount.Value;

            }

        }

    }

}


