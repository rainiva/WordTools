namespace WordTools.Services
{
    /// <summary>
    /// 入口适配器（窗体控件、自动化预设）交给唯一请求工厂的原始输入。
    /// 只承载「用户/预设选了what」，不承载任何校验或归一规则；
    /// 规则一律在 <see cref="InsertPhotosRequestFactory"/> 内部委托唯一决策点执行。
    /// </summary>
    internal sealed class InsertPhotosInput
    {
        internal InsertPhotosRequestMode Mode { get; set; }
        internal string FolderPath { get; set; }
        internal string[] SelectedFiles { get; set; }
        internal float MinHeight { get; set; }
        internal bool NeedDescription { get; set; }
        internal bool UseFileNameAsDescription { get; set; }
        internal bool RemoveFilenameNumberPrefix { get; set; }
        internal bool UseFolderNameAsDescription { get; set; }
        internal bool IncludeRootImages { get; set; }
        internal bool IncludeSubFolderImages { get; set; }
        internal int FolderMaxDepth { get; set; } = 1;
        internal FolderTitleFormat FolderTitleFormat { get; set; } = FolderTitleFormat.CurrentFolderName;
        internal bool NeedAutoNumbering { get; set; }
        internal bool UseNativeNumbering { get; set; }
        internal int ImagesPerRow { get; set; }
        internal bool ContinueFromCursor { get; set; }
        internal int NumberAlignment { get; set; }
        internal int NumberPosition { get; set; }
    }
}
