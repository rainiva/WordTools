namespace WordTools.Services
{
    /// <summary>
    /// 插图来源模式。合同住在服务层，窗体与自动化入口都只是它的适配者（INV-DEPENDENCY：
    /// 非 Adapter service 不得依赖 <c>WordTools.Forms</c>）。
    /// </summary>
    public enum InsertPhotosRequestMode
    {
        Folder,
        SelectedFiles,
    }

    /// <summary>
    /// 一次插图运行的不可变意图快照。唯一构造点是
    /// <see cref="InsertPhotosRequestFactory.Create"/>；入口适配器只允许产出
    /// <see cref="InsertPhotosInput"/>，不得自行 new 本类型。
    /// </summary>
    public sealed class InsertPhotosRequest
    {
        private readonly string[] _selectedFiles;

        internal InsertPhotosRequest(InsertPhotosInput input, int numberAlignment, int numberPosition, FolderInsertOptions folderOptions)
        {
            Mode = input.Mode;
            FolderPath = input.FolderPath;
            _selectedFiles = input.SelectedFiles == null ? null : (string[])input.SelectedFiles.Clone();
            MinHeight = input.MinHeight;
            NeedDescription = input.NeedDescription;
            UseFileNameAsDescription = input.UseFileNameAsDescription;
            RemoveFilenameNumberPrefix = input.RemoveFilenameNumberPrefix;
            UseFolderNameAsDescription = input.UseFolderNameAsDescription;
            IncludeRootImages = input.IncludeRootImages;
            IncludeSubFolderImages = input.IncludeSubFolderImages;
            FolderOptions = folderOptions;
            NeedAutoNumbering = input.NeedAutoNumbering;
            UseNativeNumbering = input.UseNativeNumbering;
            ImagesPerRow = input.ImagesPerRow;
            ContinueFromCursor = input.ContinueFromCursor;
            NumberAlignment = numberAlignment;
            NumberPosition = numberPosition;
        }

        public InsertPhotosRequestMode Mode { get; }
        public string FolderPath { get; }
        public string[] SelectedFiles => _selectedFiles == null ? null : (string[])_selectedFiles.Clone();
        public float MinHeight { get; }
        public bool NeedDescription { get; }
        public bool UseFileNameAsDescription { get; }
        public bool RemoveFilenameNumberPrefix { get; }
        public bool UseFolderNameAsDescription { get; }
        public bool IncludeRootImages { get; }
        public bool IncludeSubFolderImages { get; }
        public FolderInsertOptions FolderOptions { get; }
        public bool NeedAutoNumbering { get; }
        public bool UseNativeNumbering { get; }

        /// <summary>
        /// 图片行的目标图片列数，合法范围 1..4，默认 2（与历史固定两列行为一致）。
        /// 默认值在请求边界确定一次；下游不得再次解释或静默修正。
        /// </summary>
        public int ImagesPerRow { get; }

        /// <summary>
        /// 从光标所在单元格接续插图；只对「选择文件」模式有效，且不持久化。
        /// </summary>
        public bool ContinueFromCursor { get; }

        public int NumberAlignment { get; }
        public int NumberPosition { get; }
    }
}
