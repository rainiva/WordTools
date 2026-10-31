using System;
using System.Collections.Generic;

namespace WordTools.Services.Settings
{
    /// <summary>保存结果：分作用域写入计数与结构化错误（部分失败不误报成功）。</summary>
    public sealed class InsertPhotosSaveResult
    {
        public int DocumentWrites { get; set; }
        public int UserWrites { get; set; }
        public int SessionWrites { get; set; }
        public List<string> Errors { get; } = new List<string>();
        public bool Ok => Errors.Count == 0;
    }

    /// <summary>
    /// 有效插图设置的读取入口与显式保存命令的唯一用例入口（INV-WRITER）。
    /// 只按作用域调用 store，不含 UI 控件读取、Word 选择区判断或业务请求构造。
    /// </summary>
    public sealed class InsertPhotosSettingsService
    {
        private readonly IInsertPhotosUserSettingsStore _user;
        private readonly IInsertPhotosDocumentSettingsStore _document;
        private readonly IInsertPhotosSessionSettingsStore _session;

        public InsertPhotosSettingsService(
            IInsertPhotosUserSettingsStore user,
            IInsertPhotosDocumentSettingsStore document,
            IInsertPhotosSessionSettingsStore session)
        {
            _user = user ?? throw new ArgumentNullException(nameof(user));
            _document = document ?? throw new ArgumentNullException(nameof(document));
            _session = session ?? throw new ArgumentNullException(nameof(session));
        }

        public InsertPhotosSettingsSnapshot LoadEffective(object document)
        {
            var user = _user.Load();
            var doc = document != null ? _document.Load(document) : null;
            var session = _session.Load();
            return InsertPhotosSettingsResolver.Resolve(document != null, doc, user, session);
        }

        /// <summary>文件夹选择器等场景读取“未来无文档上下文”的用户默认目录（仅注册表）。</summary>
        public string LoadLastFolderUserDefault() => _user.Load().LastFolderPath;

        /// <summary>记住用户选定的目录：只更新用户默认的 last-folder，不触碰其它键或文档属性。</summary>
        public void SaveLastFolderUserDefault(string folderPath)
        {
            var user = _user.Load();
            user.LastFolderPath = folderPath ?? "";
            _user.Save(user);
        }

        /// <summary>读取当前 Word 会话每行图片数。</summary>
        public int LoadImagesPerRowSession() => _session.Load().ImagesPerRow;

        /// <summary>保存当前 Word 会话每行图片数（1..4，仅会话，不落注册表）。</summary>
        public void SaveImagesPerRowSession(int imagesPerRow)
            => _session.Save(new InsertPhotosSessionSettings { ImagesPerRow = imagesPerRow });

        public InsertPhotosSaveResult SaveEffective(object document, InsertPhotosSettingsSaveCommand command)
        {
            var result = new InsertPhotosSaveResult();
            if (command == null)
            {
                result.Errors.Add("保存命令为空。");
                return result;
            }

            // 用户作用域：读-合并-写，未请求持久化 folder 时保留既有目录值，避免清空。
            try
            {
                var user = _user.Load();
                ApplyToUser(user, command);
                _user.Save(user);
                result.UserWrites = 1;
            }
            catch (Exception ex)
            {
                result.Errors.Add("用户默认值写入失败: " + ex.Message);
            }

            // 文档作用域：仅在有文档上下文时写当前文档值（与用户默认是两个作用域事实）。
            if (document != null)
            {
                try
                {
                    var doc = _document.Load(document);
                    ApplyToDocument(doc, command);
                    _document.Save(document, doc);
                    result.DocumentWrites = 1;
                }
                catch (Exception ex)
                {
                    result.Errors.Add("文档属性写入失败: " + ex.Message);
                }
            }

            // 会话作用域：越界由 store 抛出并结构化记录，不回滚其它作用域。
            try
            {
                _session.Save(new InsertPhotosSessionSettings { ImagesPerRow = command.ImagesPerRow });
                result.SessionWrites = 1;
            }
            catch (Exception ex)
            {
                result.Errors.Add("会话布局写入失败: " + ex.Message);
            }

            return result;
        }

        private static void ApplyToUser(InsertPhotosUserSettings user, InsertPhotosSettingsSaveCommand command)
        {
            user.LastImageHeightCm = command.LastImageHeightCm;
            if (command.PersistLastFolderPath) user.LastFolderPath = command.LastFolderPath;
            user.NeedDescription = command.NeedDescription;
            user.UseFilenameAsDescription = command.UseFilenameAsDescription;
            user.UseFolderNameAsDescription = command.UseFolderNameAsDescription;
            user.RemoveFilenameNumberPrefix = command.RemoveFilenameNumberPrefix;
            user.IncludeRootImages = command.IncludeRootImages;
            user.IncludeSubFolderImages = command.IncludeSubFolderImages;
            user.FolderMaxDepth = command.FolderMaxDepth;
            user.FolderTitleFormat = command.FolderTitleFormat;
            user.AutoNumbering = command.AutoNumbering;
            user.UseNativeNumbering = command.UseNativeNumbering;
            user.NumberAlignment = command.NumberAlignment;
            user.NumberPosition = command.NumberPosition;
        }

        private static void ApplyToDocument(InsertPhotosDocumentSettings doc, InsertPhotosSettingsSaveCommand command)
        {
            doc.LastImageHeightCm = command.LastImageHeightCm;
            if (command.PersistLastFolderPath) doc.LastFolderPath = command.LastFolderPath;
            doc.NeedDescription = command.NeedDescription;
            doc.UseFilenameAsDescription = command.UseFilenameAsDescription;
            doc.UseFolderNameAsDescription = command.UseFolderNameAsDescription;
            doc.RemoveFilenameNumberPrefix = command.RemoveFilenameNumberPrefix;
            doc.IncludeRootImages = command.IncludeRootImages;
            doc.IncludeSubFolderImages = command.IncludeSubFolderImages;
            doc.FolderMaxDepth = command.FolderMaxDepth;
            doc.FolderTitleFormat = command.FolderTitleFormat;
        }
    }
}
