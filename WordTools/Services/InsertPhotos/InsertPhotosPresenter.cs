using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using WordTools.Services.Settings;
using WordTools.Services.Images;
using WordApplication = Microsoft.Office.Interop.Word.Application;

namespace WordTools.Services
{
    /// <summary>
    /// 插图窗体的唯一编排入口：设置读取、提交前校验、文件选择结果解释、
    /// 自动化预设投影与请求构造都在这里，窗体只剩布局、控件同步与事件转发。
    ///
    /// 本类不引用任何 WinForms 类型：与界面的全部耦合都经 <see cref="IInsertPhotosViewPort"/>，
    /// 因此可在无窗体、无 Word 上下文（<c>application = null</c>）下被测。
    /// 编号归一不在这里重复实现：只把用户选定的原始值交给唯一决策点
    /// <see cref="Numbering.NumberingOptionsPolicy"/>（经 <see cref="InsertPhotosRequestFactory"/>）。
    /// </summary>
    internal sealed class InsertPhotosPresenter
    {
        private readonly IInsertPhotosViewPort _view;
        private readonly InsertPhotosSettingsService _settings;
        private readonly WordApplication _application;
        private readonly InsertPhotosRequestFactory _requestFactory = new InsertPhotosRequestFactory();

        internal InsertPhotosPresenter(
            IInsertPhotosViewPort view,
            InsertPhotosSettingsService settings,
            WordApplication application)
        {
            _view = view ?? throw new ArgumentNullException(nameof(view));
            _settings = settings ?? throw new ArgumentNullException(nameof(settings));
            _application = application;
        }

        /// <summary>
        /// 打开窗体时的初始状态：设置快照 → 已有原生编号 → 自动化预设（仅门闩开启时）。
        /// 三者按此顺序投影成一份状态后一次性渲染，避免逐控件赋值时被联动事件反复改写。
        /// </summary>
        internal void Initialize()
        {
            try
            {
                var state = InsertPhotosFormState.FromSnapshot(_settings.LoadEffective(CurrentDocument));
                ApplyExistingNativeNumberingDefaults(state);

                if (InsertPhotosAutomationGate.IsEnabled)
                {
                    ApplyPreset(state, InsertPhotosAutomationGate.ResolveFormPresetFromEnvironment());
                    if (InsertPhotosAutomationGate.TryGetPresetFolderPath(out string presetFolder))
                    {
                        state.FolderPath = presetFolder;
                    }
                }

                _view.Render(state);
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[InsertPhotosPresenter] Initialize error: {ex.Message}");
            }
        }

        internal void BrowseFolder()
        {
            var state = _view.CaptureState();
            string initialPath = string.IsNullOrEmpty(state.FolderPath)
                ? _settings.LoadLastFolderUserDefault()
                : state.FolderPath;

            string picked = _view.PickFolder(initialPath);
            if (string.IsNullOrEmpty(picked))
            {
                return;
            }

            state.FolderPath = picked;
            _view.Render(state);
            SaveLastFolderUserDefaultSafe(picked);
        }

        internal void SaveImagesPerRow(int imagesPerRow)
        {
            try
            {
                _settings.SaveImagesPerRowSession(imagesPerRow);
            }
            catch (Exception ex)
            {
                _view.ShowSaveFailure("会话布局写入失败: " + ex.Message);
            }
        }

        internal static InsertPhotosNumberingUiState ProjectNumberingState(InsertPhotosFormState state)
        {
            if (state == null) throw new ArgumentNullException(nameof(state));

            var numbering = state.ToNumberingUiState();
            numbering.AutoNumberingEnabled = state.DescriptionSource != InsertPhotosDescriptionSource.None;
            numbering.AutoNumbering = numbering.AutoNumberingEnabled && state.AutoNumbering;
            numbering.UseNativeNumbering = numbering.AutoNumbering && state.UseNativeNumbering;
            numbering.ApplyNativeNumberingConstraints();
            return numbering;
        }

        internal System.Collections.Generic.Dictionary<string, object> CaptureAutomationPeekSnapshot()
            => _view.CaptureState().ToAutomationPeekSnapshot();

        internal string BuildAutomationStateJson()
            => _view.CaptureState().ToAutomationStateJson();

        /// <summary>
        /// 「插入文件夹」入口。校验顺序与拒绝原因都是产品判据，不与「选择文件」入口互换：
        /// 目录范围与接续两条在文件夹入口特有，且必须在扫描之前拒绝。
        /// </summary>
        internal void InsertFromFolder()
        {
            try
            {
                var state = _view.CaptureState();
                string folderPath = (state.FolderPath ?? string.Empty).Trim();

                if (folderPath.Length == 0)
                {
                    _view.ShowValidationError("请选择文件夹！", InsertPhotosValidationTarget.None);
                    return;
                }

                if (!Directory.Exists(folderPath))
                {
                    _view.ShowValidationError(
                        "所选文件夹不存在，可能已被移动、删除，或当前不可访问。请重新选择有效文件夹。",
                        InsertPhotosValidationTarget.FolderPath);
                    return;
                }

                if (!BatchInsertPreflight.IsFolderScopeValid(
                    state.IncludeRootImages, state.IncludeSubFolderImages))
                {
                    _view.ShowValidationError(
                        "请至少勾选「根目录」或「子目录」之一。",
                        InsertPhotosValidationTarget.None);
                    return;
                }

                if (state.ContinueFromCursor)
                {
                    // 双保险：按钮在接续勾选时已被窗体禁用，但键盘路径也要在扫描前拒绝。
                    _view.ShowValidationError(
                        "接续插图目前仅支持「选择文件」。插入文件夹会生成分组标题，无法从当前行中间安全接续。",
                        InsertPhotosValidationTarget.None);
                    return;
                }

                if (!ImageDimensionPolicy.ValidateAndConvertHeight(state.ImageHeightText, CultureInfo.CurrentCulture, out float minHeight))
                {
                    _view.ShowValidationError(
                        "输入的高度无效，请输入大于 0 的数字。",
                        InsertPhotosValidationTarget.ImageHeight);
                    return;
                }

                // 文件夹入口按定义不能接续：恒传 false，而不是信任界面上的勾选。
                // 目录范围两个标志只属于本入口，取自界面勾选。
                var request = _requestFactory.Create(
                    BuildInput(
                        state,
                        InsertPhotosRequestMode.Folder,
                        folderPath,
                        null,
                        minHeight,
                        false,
                        state.IncludeRootImages,
                        state.IncludeSubFolderImages));
                // Validate the complete request before persisting any folder options.
                SaveSettings(state, folderPath);
                _view.SetPendingRequest(request);
                _view.AcceptAndClose();
            }
            catch (Exception ex)
            {
                _view.ShowOperationFailure(string.Format("操作失败: {0}", ex.Message));
            }
        }

        /// <summary>
        /// 「选择文件」入口：门闩开启时预设文件列表取代模态对话框（headless E2E 用）。
        /// 取消选择必须原样返回——不产生请求、不写设置、不关窗。
        /// </summary>
        internal void SelectFiles()
        {
            try
            {
                string[] selectedFiles;
                if (InsertPhotosAutomationGate.IsEnabled
                    && InsertPhotosAutomationGate.TryGetPresetSelectedFiles(out string[] presetFiles))
                {
                    selectedFiles = presetFiles;
                }
                else
                {
                    selectedFiles = _view.PickImageFiles(_settings.LoadLastFolderUserDefault());
                }

                if (selectedFiles == null || selectedFiles.Length == 0)
                {
                    return;
                }

                SaveLastFolderUserDefaultSafe(FileService.GetParentFolder(selectedFiles[0]));

                var state = _view.CaptureState();
                if (!ImageDimensionPolicy.ValidateAndConvertHeight(state.ImageHeightText, CultureInfo.CurrentCulture, out float minHeight))
                {
                    _view.ShowValidationError(
                        "输入的高度无效，请输入大于 0 的数字。",
                        InsertPhotosValidationTarget.ImageHeight);
                    return;
                }

                SaveSettings(state, (state.FolderPath ?? string.Empty).Trim());

                _view.SetPendingRequest(_requestFactory.Create(
                    BuildInput(
                        state,
                        InsertPhotosRequestMode.SelectedFiles,
                        null,
                        selectedFiles,
                        minHeight,
                        state.ContinueFromCursor,
                        // 目录范围标志只属于「插入文件夹」语义；基线的选择文件入口从不携带它们，
                        // 此处按 false 传递以保持载荷逐字节等价（下游 Folder 分支之外不消费，属另一件事）。
                        false,
                        false)));
                _view.AcceptAndClose();
            }
            catch (Exception ex)
            {
                _view.ShowOperationFailure(string.Format("操作失败: {0}", ex.Message));
            }
        }

        private object CurrentDocument => _application != null ? _application.ActiveDocument : null;

        private void ApplyExistingNativeNumberingDefaults(InsertPhotosFormState state)
        {
            try
            {
                bool found = InsertPhotosNumberingDefaultsReader.TryReadFromCurrentTable(
                    _application,
                    out int existingAlignment);

                var numbering = state.ToNumberingUiState();
                numbering.ApplyExistingNativeNumberingDefaults(found, existingAlignment);
                state.NumberPosition = numbering.NumberPosition;
                state.NumberAlignment = numbering.NumberAlignment;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[InsertPhotosPresenter] ApplyExistingNativeNumberingDefaults error: {ex.Message}");
            }
        }

        private static void ApplyPreset(InsertPhotosFormState state, InsertPhotosAutomationFormPreset preset)
        {
            if (preset == null)
            {
                return;
            }

            if (preset.UseFileNameAsDescription)
            {
                state.DescriptionSource = InsertPhotosDescriptionSource.Filename;
            }
            else if (preset.UseFolderNameAsDescription)
            {
                state.DescriptionSource = InsertPhotosDescriptionSource.FolderName;
            }
            else if (preset.NeedDescription)
            {
                state.DescriptionSource = InsertPhotosDescriptionSource.Manual;
            }
            else
            {
                state.DescriptionSource = InsertPhotosDescriptionSource.None;
            }

            state.RemoveFilenameNumberPrefix = preset.RemoveFilenameNumberPrefix;

            // 每行图片数与接续开关来自预设；UI peek 与请求构造必须输出同值。
            state.ImagesPerRow = InsertPhotosLayoutUiState.NormalizeImagesPerRow(preset.ImagesPerRow);
            state.ContinueFromCursor = preset.ContinueFromCursor;

            // 高度：默认留空自适应；特定用例可注入固定 cm。
            state.ImageHeightText = preset.MinHeightCm.HasValue && preset.MinHeightCm.Value > 0
                ? preset.MinHeightCm.Value.ToString(CultureInfo.InvariantCulture)
                : string.Empty;

            state.IncludeRootImages = preset.IncludeRootImages;
            state.IncludeSubFolderImages = preset.IncludeSubFolderImages;
            state.FolderMaxDepth = preset.FolderMaxDepth;
            state.FolderTitleFormat = preset.FolderTitleFormat;
            state.AutoNumbering = preset.NeedAutoNumbering;
            state.UseNativeNumbering = preset.UseNativeNumbering;
            state.NumberAlignment = preset.NumberAlignment == 1 ? 1 : 2;
            state.NumberPosition = preset.NumberPosition == 2 ? 2 : 1;
        }

        private InsertPhotosInput BuildInput(
            InsertPhotosFormState state,
            InsertPhotosRequestMode mode,
            string folderPath,
            string[] selectedFiles,
            float minHeight,
            bool continueFromCursor,
            bool includeRootImages,
            bool includeSubFolderImages)
        {
            return new InsertPhotosInput
            {
                Mode = mode,
                FolderPath = folderPath,
                SelectedFiles = selectedFiles,
                MinHeight = minHeight,
                NeedDescription = state.DescriptionSource == InsertPhotosDescriptionSource.Manual,
                UseFileNameAsDescription = state.DescriptionSource == InsertPhotosDescriptionSource.Filename,
                UseFolderNameAsDescription = state.DescriptionSource == InsertPhotosDescriptionSource.FolderName,
                RemoveFilenameNumberPrefix = state.RemoveFilenameNumberPrefix,
                IncludeRootImages = includeRootImages,
                IncludeSubFolderImages = includeSubFolderImages,
                FolderMaxDepth = mode == InsertPhotosRequestMode.Folder ? state.FolderMaxDepth : 1,
                FolderTitleFormat = mode == InsertPhotosRequestMode.Folder
                    ? state.FolderTitleFormat : FolderTitleFormat.CurrentFolderName,
                NeedAutoNumbering = state.AutoNumbering,
                UseNativeNumbering = state.UseNativeNumbering,
                NumberAlignment = state.NumberAlignment,
                NumberPosition = state.NumberPosition,
                ImagesPerRow = state.ImagesPerRow,
                ContinueFromCursor = continueFromCursor,
            };
        }

        private void SaveSettings(InsertPhotosFormState state, string folderPath)
        {
            try
            {
                var command = InsertPhotosSettingsCommandMapper.Map(
                    (state.ImageHeightText ?? string.Empty).Trim(),
                    folderPath,
                    state.DescriptionSource == InsertPhotosDescriptionSource.Manual,
                    state.DescriptionSource == InsertPhotosDescriptionSource.Filename,
                    state.DescriptionSource == InsertPhotosDescriptionSource.FolderName,
                    state.RemoveFilenameNumberPrefix,
                    state.IncludeRootImages,
                    state.IncludeSubFolderImages,
                    state.AutoNumbering,
                    state.UseNativeNumbering,
                    state.NumberAlignment == 2,
                    state.NumberPosition == 2,
                    state.ImagesPerRow,
                    state.FolderMaxDepth,
                    state.FolderTitleFormat);

                var result = _settings.SaveEffective(CurrentDocument, command);
                if (!result.Ok)
                {
                    // 写失败必须显式反馈（默认测试为无界面 fake），禁止静默伪成功。
                    _view.ShowSaveFailure(string.Join(Environment.NewLine, result.Errors));
                }
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[InsertPhotosPresenter] SaveSettings error: {ex.Message}");
            }
        }

        private void SaveLastFolderUserDefaultSafe(string folderPath)
        {
            try
            {
                _settings.SaveLastFolderUserDefault(folderPath);
            }
            catch (SettingsWriteException ex)
            {
                _view.ShowSaveFailure(ex.Message);
            }
        }
    }
}
