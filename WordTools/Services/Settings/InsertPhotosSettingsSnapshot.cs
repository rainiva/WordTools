namespace WordTools.Services.Settings
{
    /// <summary>有效值的来源，用于诊断与 UI 提示（INV-SOURCE：投影可标注来源，来源本身不是权威）。</summary>
    public enum SettingSource
    {
        /// <summary>键自身默认值（文档在作用域内但对应属性缺失时使用，不回退用户注册表）。</summary>
        KeyDefault,
        /// <summary>用户注册表默认值。</summary>
        UserDefault,
        /// <summary>当前文档自定义属性覆盖值。</summary>
        DocumentOverride,
    }

    /// <summary>
    /// 用户级（HKCU\Software\WordTools）插图设置记录。字段类型化，不暴露注册表键名。
    /// 默认值即“注册表缺失时”的可观察结果，与 <c>ConfigService</c> 逐键解析保持一致。
    /// </summary>
    public sealed class InsertPhotosUserSettings
    {
        public string LastImageHeightCm { get; set; } = "";
        public string LastFolderPath { get; set; } = "";
        public bool NeedDescription { get; set; }
        public bool UseFilenameAsDescription { get; set; }
        public bool UseFolderNameAsDescription { get; set; }
        public bool RemoveFilenameNumberPrefix { get; set; }
        public bool IncludeRootImages { get; set; } = true;
        public bool IncludeSubFolderImages { get; set; } = true;
        public int FolderMaxDepth { get; set; } = 1;
        public FolderTitleFormat FolderTitleFormat { get; set; } = FolderTitleFormat.CurrentFolderName;
        public bool AutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }
        public int NumberAlignment { get; set; } = 2;
        public int NumberPosition { get; set; } = 1;
    }

    /// <summary>
    /// 文档作用域可覆盖键的记录。<c>null</c> 表示文档自定义属性缺失；
    /// 图片高度的显式空值由 store 归一为空串且保持非 <c>null</c>（区分“缺失”与“显式清空”）。
    /// </summary>
    public sealed class InsertPhotosDocumentSettings
    {
        public string LastImageHeightCm { get; set; }
        public string LastFolderPath { get; set; }
        public bool? NeedDescription { get; set; }
        public bool? UseFilenameAsDescription { get; set; }
        public bool? UseFolderNameAsDescription { get; set; }
        public bool? RemoveFilenameNumberPrefix { get; set; }
        public bool? IncludeRootImages { get; set; }
        public bool? IncludeSubFolderImages { get; set; }
        public int? FolderMaxDepth { get; set; }
        public FolderTitleFormat? FolderTitleFormat { get; set; }
    }

    /// <summary>Word 进程会话级布局状态。仅存内存，重启恢复默认 2。</summary>
    public sealed class InsertPhotosSessionSettings
    {
        public int ImagesPerRow { get; set; } = 2;
    }

    /// <summary>合并后的有效插图设置（读取投影）。仅表达值与来源，不引用 Document/Registry/控件。</summary>
    public sealed class InsertPhotosSettingsSnapshot
    {
        public string LastImageHeightCm { get; set; }
        public SettingSource LastImageHeightCmSource { get; set; }
        public string LastFolderPath { get; set; }
        public SettingSource LastFolderPathSource { get; set; }
        public bool NeedDescription { get; set; }
        public SettingSource NeedDescriptionSource { get; set; }
        public bool UseFilenameAsDescription { get; set; }
        public SettingSource UseFilenameAsDescriptionSource { get; set; }
        public bool UseFolderNameAsDescription { get; set; }
        public SettingSource UseFolderNameAsDescriptionSource { get; set; }
        public bool RemoveFilenameNumberPrefix { get; set; }
        public SettingSource RemoveFilenameNumberPrefixSource { get; set; }
        public bool IncludeRootImages { get; set; }
        public SettingSource IncludeRootImagesSource { get; set; }
        public bool IncludeSubFolderImages { get; set; }
        public SettingSource IncludeSubFolderImagesSource { get; set; }
        public int FolderMaxDepth { get; set; } = 1;
        public SettingSource FolderMaxDepthSource { get; set; }
        public FolderTitleFormat FolderTitleFormat { get; set; } = FolderTitleFormat.CurrentFolderName;
        public SettingSource FolderTitleFormatSource { get; set; }

        // 用户级编号键（无文档维度）。
        public bool AutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }
        public int NumberAlignment { get; set; }
        public int NumberPosition { get; set; }

        // 会话级。
        public int ImagesPerRow { get; set; }
    }

    /// <summary>
    /// 显式保存命令。与读取投影分离，允许调用方表达“哪些键需要持久化”
    /// （<see cref="PersistLastFolderPath"/>），从而复刻现有仅对有效目录写入 folder 的行为。
    /// </summary>
    public sealed class InsertPhotosSettingsSaveCommand
    {
        public int FolderMaxDepth { get; set; } = 1;
        public FolderTitleFormat FolderTitleFormat { get; set; } = FolderTitleFormat.CurrentFolderName;
        public string LastImageHeightCm { get; set; } = "";
        public bool PersistLastFolderPath { get; set; }
        public string LastFolderPath { get; set; } = "";
        public bool NeedDescription { get; set; }
        public bool UseFilenameAsDescription { get; set; }
        public bool UseFolderNameAsDescription { get; set; }
        public bool RemoveFilenameNumberPrefix { get; set; }
        public bool IncludeRootImages { get; set; } = true;
        public bool IncludeSubFolderImages { get; set; } = true;
        public bool AutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }
        public int NumberAlignment { get; set; } = 2;
        public int NumberPosition { get; set; } = 1;
        public int ImagesPerRow { get; set; } = 2;
    }
}
