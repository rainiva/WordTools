using System;



namespace WordTools.Services

{

    /// <summary>

    /// UI 自动化表单选项，与 Phase B headless E2E 及真实 Ribbon 默认流程对齐。

    /// </summary>

    public sealed class InsertPhotosAutomationFormPreset

    {

        public bool UseFileNameAsDescription { get; set; }

        public bool UseFolderNameAsDescription { get; set; }

        public bool RemoveFilenameNumberPrefix { get; set; }

        public bool NeedDescription { get; set; }

        public bool NeedAutoNumbering { get; set; }

        public bool UseNativeNumbering { get; set; }

        public bool IncludeRootImages { get; set; } = true;

        public bool IncludeSubFolderImages { get; set; } = true;

        public int FolderMaxDepth { get; set; } = 1;

        public FolderTitleFormat FolderTitleFormat { get; set; } = FolderTitleFormat.CurrentFolderName;

        public int NumberAlignment { get; set; } = 2;

        public int NumberPosition { get; set; } = 1;

        /// <summary>每行图片数（1..4），默认 2；与窗体数值控件同值。</summary>
        public int ImagesPerRow { get; set; } = 2;

        /// <summary>接续插图（仅选择文件）；默认关闭，不持久化。</summary>
        public bool ContinueFromCursor { get; set; }

        /// <summary>最小高度（cm）；null 表示留空、按单元格自适应。</summary>

        public float? MinHeightCm { get; set; }

    }



    public static partial class InsertPhotosAutomationGate

    {

        public const string CaseIdEnvVar = "WORDTOOLS_UI_AUTOMATION_CASE_ID";



        public static string GetCaseId()
        {
            var fromFile = ReadConfigField("case_id");
            if (!string.IsNullOrWhiteSpace(fromFile))
            {
                return fromFile.Trim();
            }

            return Environment.GetEnvironmentVariable(CaseIdEnvVar)?.Trim();
        }



        public static InsertPhotosAutomationFormPreset ResolveFormPreset(string caseId)

        {

            var normalized = NormalizeCaseId(caseId);

            switch (normalized)

            {

                case "AC-UI-B05":

                    return FilenamePreset(needAutoNumbering: false);

                case "AC-UI-B07":

                    return FilenamePreset(includeRootImages: true, includeSubFolderImages: false);

                case "AC-CFG-01":

                    return FilenamePreset(includeRootImages: true, includeSubFolderImages: false);

                case "AC-UI-B08":

                    return FilenamePreset(includeRootImages: false, includeSubFolderImages: true);

                case "AC-UI-B09":

                    return NoDescriptionPreset();

                case "AC-UI-B10":

                    return FilenamePreset(numberAlignment: 2, numberPosition: 2);

                case "AC-UI-B11":

                    return FolderNamePreset();

                case "AC-UI-B12":

                    return ManualDescriptionPreset();

                case "AC-UI-B14":

                    return FilenamePreset(numberAlignment: 1, numberPosition: 1);

                case "AC-UI-B15":

                    return FilenamePreset(minHeightCm: 3f);

                case "AC-UI-B04":

                    return FilenamePreset();

                case "AC-UI-NCOL1":

                    return FilenamePreset(imagesPerRow: 1);

                case "AC-UI-NCOL2":

                    return FilenamePreset(imagesPerRow: 2);

                case "AC-UI-NCOL3":

                    return FilenamePreset(imagesPerRow: 3);

                case "AC-UI-NCOL4":

                    return FilenamePreset(imagesPerRow: 4);

                case "AC-UI-NCOL3-TAIL":

                    // 3 列 + 2 个文件 → 末行余数 1 格，用于验证 N/A 范围
                    return FilenamePreset(imagesPerRow: 3);

                case "AC-UI-NCOL4-TAIL":

                    // 4 列 + 3 个文件 → 末行余数 1 格，用于验证 N/A 范围
                    return FilenamePreset(imagesPerRow: 4);

                case "AC-UI-CONT-2":

                    // 接续 + 每行 2 张、不写描述：2 张图片从第 2 列开始必然触发中间插行，
                    // 用于真实 FlaUI 验证高风险确认的 3 秒前台倒计时。
                    return new InsertPhotosAutomationFormPreset
                    {
                        UseFileNameAsDescription = false,
                        UseFolderNameAsDescription = false,
                        NeedDescription = false,
                        NeedAutoNumbering = false,
                        IncludeRootImages = true,
                        IncludeSubFolderImages = true,
                        ImagesPerRow = 2,
                        ContinueFromCursor = true,
                    };

                case "AC-UI-COLUMN-EXPAND":

                    // 2 列表格 + 每行 4 张。扩列能力已删除，此预设现在与
                    // AC-UI-COLUMN-MISMATCH 一样应在写前被列数校验拒绝。
                    return new InsertPhotosAutomationFormPreset
                    {
                        UseFileNameAsDescription = false,
                        UseFolderNameAsDescription = false,
                        NeedDescription = false,
                        NeedAutoNumbering = false,
                        IncludeRootImages = true,
                        IncludeSubFolderImages = true,
                        ImagesPerRow = 4,
                        ContinueFromCursor = false,
                    };

                case "AC-UI-NEW-ROW-AFTER-MERGED":

                    // 普通 4 列模板行 + 合并尾行：
                    // 接续从第 2 列放 5 张，必然新增图片行与描述行，
                    // 用于真实 FlaUI 验证新行风险确认与最终行列形。
                    return new InsertPhotosAutomationFormPreset
                    {
                        UseFileNameAsDescription = true,
                        UseFolderNameAsDescription = false,
                        NeedDescription = true,
                        NeedAutoNumbering = false,
                        IncludeRootImages = true,
                        IncludeSubFolderImages = true,
                        ImagesPerRow = 4,
                        ContinueFromCursor = true,
                    };

                case "AC-UI-COLUMN-MISMATCH":

                    // 2 列目标行 + 每行 4 张：
                    // 列数校验必须在写前终止，只弹不可继续的人话提示。
                    return new InsertPhotosAutomationFormPreset
                    {
                        UseFileNameAsDescription = false,
                        UseFolderNameAsDescription = false,
                        NeedDescription = false,
                        NeedAutoNumbering = false,
                        IncludeRootImages = true,
                        IncludeSubFolderImages = true,
                        ImagesPerRow = 4,
                        ContinueFromCursor = false,
                    };

                default:

                    return FilenamePreset();

            }

        }



        public static InsertPhotosAutomationFormPreset ResolveFormPresetFromEnvironment()

        {

            return ResolveFormPreset(GetCaseId());

        }



        private static InsertPhotosAutomationFormPreset FilenamePreset(

            bool needAutoNumbering = true,

            bool includeRootImages = true,

            bool includeSubFolderImages = true,

            int numberAlignment = 2,

            int numberPosition = 1,

            float? minHeightCm = null,

            int imagesPerRow = 2)

        {

            return new InsertPhotosAutomationFormPreset

            {

                UseFileNameAsDescription = true,

                NeedAutoNumbering = needAutoNumbering,

                IncludeRootImages = includeRootImages,

                IncludeSubFolderImages = includeSubFolderImages,

                NumberAlignment = numberAlignment,

                NumberPosition = numberPosition,

                MinHeightCm = minHeightCm,

                ImagesPerRow = imagesPerRow,

            };

        }



        private static InsertPhotosAutomationFormPreset NoDescriptionPreset()

        {

            return new InsertPhotosAutomationFormPreset

            {

                UseFileNameAsDescription = false,

                UseFolderNameAsDescription = false,

                NeedDescription = false,

                NeedAutoNumbering = false,

                IncludeRootImages = true,

                IncludeSubFolderImages = true,

            };

        }



        private static InsertPhotosAutomationFormPreset FolderNamePreset()

        {

            return new InsertPhotosAutomationFormPreset

            {

                UseFileNameAsDescription = false,

                UseFolderNameAsDescription = true,

                NeedAutoNumbering = true,

                IncludeRootImages = true,

                IncludeSubFolderImages = true,

                NumberAlignment = 2,

                NumberPosition = 1,

            };

        }



        private static InsertPhotosAutomationFormPreset ManualDescriptionPreset()

        {

            return new InsertPhotosAutomationFormPreset

            {

                NeedDescription = true,

                UseFileNameAsDescription = false,

                UseFolderNameAsDescription = false,

                NeedAutoNumbering = true,

                NumberAlignment = 2,

                NumberPosition = 1,

            };

        }



        private static string NormalizeCaseId(string caseId)

        {

            return string.IsNullOrWhiteSpace(caseId)

                ? string.Empty

                : caseId.Trim().ToUpperInvariant();

        }

    }

}


