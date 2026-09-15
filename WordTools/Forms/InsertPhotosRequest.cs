namespace WordTools.Forms
{
    public enum InsertPhotosRequestMode
    {
        Folder,
        SelectedFiles,
    }

    public sealed class InsertPhotosRequest
    {
        public InsertPhotosRequestMode Mode { get; set; }
        public string FolderPath { get; set; }
        public string[] SelectedFiles { get; set; }
        public float MinHeight { get; set; }
        public bool NeedDescription { get; set; }
        public bool UseFileNameAsDescription { get; set; }
        public bool RemoveFilenameNumberPrefix { get; set; }
        public bool UseFolderNameAsDescription { get; set; }
        public bool IncludeRootImages { get; set; }
        public bool IncludeSubFolderImages { get; set; }
        public bool NeedAutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }

        /// <summary>
        /// 图片行的目标图片列数，合法范围 1..4，默认 2（与历史固定两列行为一致）。
        /// 默认值在请求边界确定一次；下游不得再次解释或静默修正。
        /// </summary>
        public int ImagesPerRow { get; set; } = 2;

        /// <summary>
        /// 从光标所在单元格接续插图；只对「选择文件」模式有效，且不持久化。
        /// </summary>
        public bool ContinueFromCursor { get; set; }

        // 默认值与历史「非法/未设置即居中、前置」的实际行为保持一致，
        // 避免反射构造的请求在新 fail-closed 边界上因 0 值被拒绝。
        public int NumberAlignment { get; set; } = 2;
        public int NumberPosition { get; set; } = 1;
    }
}
