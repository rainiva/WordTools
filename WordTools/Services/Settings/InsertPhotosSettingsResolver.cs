namespace WordTools.Services.Settings
{
    /// <summary>
    /// 逐键作用域解析器（纯函数，INV-OWNER）。唯一实现“文档/用户/键默认”的冲突规则；
    /// 绝不把所有键简化为同一回退（BLK-02），也不写任何介质。
    /// </summary>
    public static class InsertPhotosSettingsResolver
    {
        public static InsertPhotosSettingsSnapshot Resolve(
            bool hasDocument,
            InsertPhotosDocumentSettings document,
            InsertPhotosUserSettings user,
            InsertPhotosSessionSettings session)
        {
            var snap = new InsertPhotosSettingsSnapshot();

            // 图片高度：文档存在(含显式空)优先，否则回退用户默认。
            if (hasDocument && document != null && document.LastImageHeightCm != null)
            {
                snap.LastImageHeightCm = document.LastImageHeightCm;
                snap.LastImageHeightCmSource = SettingSource.DocumentOverride;
            }
            else
            {
                snap.LastImageHeightCm = user.LastImageHeightCm ?? "";
                snap.LastImageHeightCmSource = SettingSource.UserDefault;
            }

            // 最后目录：文档非空值优先，否则回退用户默认（复刻现有 IsNullOrEmpty 判定）。
            if (hasDocument && document != null && !string.IsNullOrEmpty(document.LastFolderPath))
            {
                snap.LastFolderPath = document.LastFolderPath;
                snap.LastFolderPathSource = SettingSource.DocumentOverride;
            }
            else
            {
                snap.LastFolderPath = user.LastFolderPath ?? "";
                snap.LastFolderPathSource = SettingSource.UserDefault;
            }

            // 描述系列布尔：传入文档时只读文档值，缺失用键默认 false，不回退用户。
            ResolveBoolWithKeyDefault(snap, document, user, hasDocument);

            // 包含范围布尔：键默认 true。
            snap.IncludeRootImages = ResolveBool(document?.IncludeRootImages, user.IncludeRootImages, hasDocument, true, out var rootSource);
            snap.IncludeRootImagesSource = rootSource;
            snap.IncludeSubFolderImages = ResolveBool(document?.IncludeSubFolderImages, user.IncludeSubFolderImages, hasDocument, true, out var subSource);
            snap.IncludeSubFolderImagesSource = subSource;

            // Old documents retain the original scan scope even when the user default scans deeper.
            snap.FolderMaxDepth = hasDocument ? document?.FolderMaxDepth ?? 1 : user.FolderMaxDepth;
            snap.FolderMaxDepthSource = hasDocument
                ? (document?.FolderMaxDepth.HasValue == true ? SettingSource.DocumentOverride : SettingSource.KeyDefault)
                : SettingSource.UserDefault;
            snap.FolderTitleFormat = hasDocument ? document?.FolderTitleFormat ?? FolderTitleFormat.CurrentFolderName : user.FolderTitleFormat;
            snap.FolderTitleFormatSource = hasDocument
                ? (document?.FolderTitleFormat.HasValue == true ? SettingSource.DocumentOverride : SettingSource.KeyDefault)
                : SettingSource.UserDefault;

            // 用户级编号键：无文档维度，直接取用户记录（store 已完成解析与夹取）。
            snap.AutoNumbering = user.AutoNumbering;
            snap.UseNativeNumbering = user.UseNativeNumbering;
            snap.NumberAlignment = user.NumberAlignment;
            snap.NumberPosition = user.NumberPosition;

            // 会话级。
            snap.ImagesPerRow = session != null ? session.ImagesPerRow : 2;

            return snap;
        }

        private static void ResolveBoolWithKeyDefault(
            InsertPhotosSettingsSnapshot snap,
            InsertPhotosDocumentSettings document,
            InsertPhotosUserSettings user,
            bool hasDocument)
        {
            snap.NeedDescription = ResolveBool(document?.NeedDescription, user.NeedDescription, hasDocument, false, out var s1);
            snap.NeedDescriptionSource = s1;
            snap.UseFilenameAsDescription = ResolveBool(document?.UseFilenameAsDescription, user.UseFilenameAsDescription, hasDocument, false, out var s2);
            snap.UseFilenameAsDescriptionSource = s2;
            snap.UseFolderNameAsDescription = ResolveBool(document?.UseFolderNameAsDescription, user.UseFolderNameAsDescription, hasDocument, false, out var s3);
            snap.UseFolderNameAsDescriptionSource = s3;
            snap.RemoveFilenameNumberPrefix = ResolveBool(document?.RemoveFilenameNumberPrefix, user.RemoveFilenameNumberPrefix, hasDocument, false, out var s4);
            snap.RemoveFilenameNumberPrefixSource = s4;
        }

        /// <summary>
        /// 有文档作用域时：文档属性存在取文档值(DocumentOverride)，缺失取键默认(KeyDefault)且不回退用户；
        /// 无文档作用域时：取用户值(UserDefault)。
        /// </summary>
        private static bool ResolveBool(bool? documentValue, bool userValue, bool hasDocument, bool keyDefault, out SettingSource source)
        {
            if (hasDocument)
            {
                if (documentValue.HasValue)
                {
                    source = SettingSource.DocumentOverride;
                    return documentValue.Value;
                }
                source = SettingSource.KeyDefault;
                return keyDefault;
            }

            source = SettingSource.UserDefault;
            return userValue;
        }
    }
}
