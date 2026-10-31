namespace WordTools.Services
{
    public static partial class InsertPhotosAutomationGate
    {
        public static bool TryBuildRequest(out InsertPhotosRequest request)
        {
            request = null;
            var caseId = GetCaseId();
            if (string.IsNullOrWhiteSpace(caseId))
            {
                return false;
            }

            var preset = ResolveFormPreset(caseId);
            if (TryGetPresetSelectedFiles(out var selectedFiles) && selectedFiles.Length > 0)
            {
                var selectedInput = CreateInputFromPreset(preset);
                selectedInput.Mode = InsertPhotosRequestMode.SelectedFiles;
                selectedInput.SelectedFiles = selectedFiles;
                request = new InsertPhotosRequestFactory().Create(selectedInput);
                return true;
            }

            if (TryGetPresetFolderPath(out var folderPath))
            {
                var folderInput = CreateInputFromPreset(preset);
                folderInput.Mode = InsertPhotosRequestMode.Folder;
                folderInput.FolderPath = folderPath;
                request = new InsertPhotosRequestFactory().Create(folderInput);
                return true;
            }

            return false;
        }

        /// <summary>
        /// 自动化入口 → 输入 DTO 的唯一映射：只做「预设语义」（cm→pt、描述来源折叠），
        /// 编号归一与合同构造一律交给 <see cref="InsertPhotosRequestFactory"/>。
        /// </summary>
        internal static InsertPhotosInput CreateInputFromPreset(InsertPhotosAutomationFormPreset preset)
        {
            var minHeight = -1f;
            if (preset.MinHeightCm.HasValue && preset.MinHeightCm.Value > 0)
            {
                minHeight = WordTools.Services.Images.ImageDimensionPolicy.ConvertCMToPoints(preset.MinHeightCm.Value);
            }

            return new InsertPhotosInput
            {
                MinHeight = minHeight,
                // 描述来源三选择在两个入口必须同义：NeedDescription 只表示「手动描述」，
                // 折叠成单一模式由编排层唯一映射负责，入口不再各自 OR 出派生语义。
                NeedDescription = preset.NeedDescription,
                UseFileNameAsDescription = preset.UseFileNameAsDescription,
                UseFolderNameAsDescription = preset.UseFolderNameAsDescription,
                RemoveFilenameNumberPrefix = preset.RemoveFilenameNumberPrefix,
                IncludeRootImages = preset.IncludeRootImages,
                IncludeSubFolderImages = preset.IncludeSubFolderImages,
                FolderMaxDepth = preset.FolderMaxDepth,
                FolderTitleFormat = preset.FolderTitleFormat,
                NeedAutoNumbering = preset.NeedAutoNumbering,
                UseNativeNumbering = preset.UseNativeNumbering,
                // 与窗体一致：每行图片数与接续开关都来自本次表单预设，不再固定两列。
                ImagesPerRow = preset.ImagesPerRow,
                ContinueFromCursor = preset.ContinueFromCursor,
                NumberAlignment = preset.NumberAlignment,
                NumberPosition = preset.NumberPosition,
            };
        }
    }
}
