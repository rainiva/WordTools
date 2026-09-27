using System;
using WordTools.Services.Numbering;

namespace WordTools.Services
{
    /// <summary>
    /// 描述来源模式。原先把「是否需要描述」写成三个互相独立的位置布尔参数，
    /// 调用链每一层都要重新解释它们的组合语义；收敛为单一枚举后，
    /// 默认值与互斥关系只在请求边界确定一次（窗体上是单选按钮组，天然互斥）。
    /// </summary>
    internal enum BatchDescriptionMode
    {
        None,
        Manual,
        FileName,
        FolderName
    }

    /// <summary>
    /// 批量插图不可变选项。
    /// 所有范围校验只在 <see cref="Create"/> 中执行一次；执行器不得再静默修正非法值，
    /// 否则非法输入会以「看起来成功」的方式落库。
    /// </summary>
    internal sealed class BatchInsertOptions
    {
        private BatchInsertOptions(
            int imagesPerRow,
            bool continueFromCursor,
            float minHeight,
            BatchDescriptionMode descriptionMode,
            bool removeFilenameNumberPrefix,
            bool needAutoNumbering,
            bool useNativeNumbering,
            int numberAlignment,
            int numberPosition,
            bool numberingWasNormalized)
        {
            ImagesPerRow = imagesPerRow;
            ContinueFromCursor = continueFromCursor;
            MinHeight = minHeight;
            DescriptionMode = descriptionMode;
            RemoveFilenameNumberPrefix = removeFilenameNumberPrefix;
            NeedAutoNumbering = needAutoNumbering;
            UseNativeNumbering = useNativeNumbering;
            NumberAlignment = numberAlignment;
            NumberPosition = numberPosition;
            NumberingWasNormalized = numberingWasNormalized;
        }

        /// <summary>图片行的目标图片列数，合法范围 1..4。</summary>
        public int ImagesPerRow { get; }

        /// <summary>接续插图；只对「选择文件」模式有效。</summary>
        public bool ContinueFromCursor { get; }

        public float MinHeight { get; }

        public BatchDescriptionMode DescriptionMode { get; }

        public bool RemoveFilenameNumberPrefix { get; }

        public bool NeedAutoNumbering { get; }

        /// <summary>起始编号是否需要读表计算：自动编号已开启且光标不在表格首行（首行没有上一行可扫）。普通模式与接续模式共用此判据。</summary>
        public bool RequiresStartNumberScan(int targetRowIndex) => NeedAutoNumbering && targetRowIndex > 1;

        public bool UseNativeNumbering { get; }

        public int NumberAlignment { get; }

        public int NumberPosition { get; }

        /// <summary>由 <see cref="NumberingOptionsPolicy"/> 标记：native+「编号在描述后」是否被归一为「在前」，供诊断使用。</summary>
        public bool NumberingWasNormalized { get; }

        /// <summary>是否需要描述行；由 <see cref="DescriptionMode"/> 单一推导。</summary>
        public bool NeedDescription => DescriptionMode != BatchDescriptionMode.None;

        public bool UseFileNameAsDescription => DescriptionMode == BatchDescriptionMode.FileName;

        public bool UseFolderNameAsDescription => DescriptionMode == BatchDescriptionMode.FolderName;

        public static BatchInsertOptions Create(
            int imagesPerRow,
            bool continueFromCursor,
            float minHeight,
            BatchDescriptionMode descriptionMode = BatchDescriptionMode.None,
            bool removeFilenameNumberPrefix = false,
            bool needAutoNumbering = false,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            if (imagesPerRow < 1 || imagesPerRow > 4)
            {
                throw new ArgumentOutOfRangeException(nameof(imagesPerRow));
            }

            // 编号选项的范围校验与 native⇒before 归一唯一由 NumberingOptionsPolicy 负责；
            // 这是 headless/自动化无法经过 UI 时的必经关口，避免执行器收到自相矛盾的选项。
            var numbering = NumberingOptionsPolicy.Normalize(
                useNativeNumbering, numberAlignment, numberPosition);

            if (!Enum.IsDefined(typeof(BatchDescriptionMode), descriptionMode))
            {
                throw new ArgumentOutOfRangeException(nameof(descriptionMode));
            }

            return new BatchInsertOptions(
                imagesPerRow,
                continueFromCursor,
                minHeight,
                descriptionMode,
                removeFilenameNumberPrefix,
                needAutoNumbering,
                useNativeNumbering,
                numbering.NumberAlignment,
                numbering.NumberPosition,
                numbering.WasNormalized);
        }
    }
}
