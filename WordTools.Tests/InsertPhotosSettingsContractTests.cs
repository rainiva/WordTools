using System.Collections.Generic;
using WordTools.Services.Settings;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// Task 4：保存命令的作用域路由合同。一次 <see cref="InsertPhotosSettingsService.SaveEffective"/>
    /// 必须按作用域产生明确的 document writes / user writes / session write，
    /// 且日志设置不混入插图设置快照（LoggingSettingsService 独立）。
    /// 复刻现有 SaveConfiguration 语义：folder 仅在有效时持久化，其余 doc 级键整表写 doc+用户默认。
    /// </summary>
    public class InsertPhotosSettingsContractTests
    {
        [Fact]
        public void Folder_options_save_to_user_and_document_even_without_last_folder_persistence()
        {
            var user = new FakeUserStore();
            var document = new FakeDocStore();
            var service = new InsertPhotosSettingsService(user, document, new FakeSessionStore());
            var command = Command(persistFolder: false);
            command.FolderMaxDepth = 3;
            command.FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath;
            Assert.True(service.SaveEffective(new object(), command).Ok);
            Assert.Equal(3, user.Saved.FolderMaxDepth);
            Assert.Equal(3, document.Saved.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, user.Saved.FolderTitleFormat);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, document.Saved.FolderTitleFormat);
            Assert.Equal(@"C:\keepme", user.Saved.LastFolderPath);
        }

        [Fact]
        public void Remembering_last_folder_preserves_user_folder_options()
        {
            var user = new FakeUserStore();
            user.Value.FolderMaxDepth = 0;
            user.Value.FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath;
            var service = new InsertPhotosSettingsService(user, new FakeDocStore(), new FakeSessionStore());
            service.SaveLastFolderUserDefault(@"C:\new");
            Assert.Equal(0, user.Saved.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, user.Saved.FolderTitleFormat);
        }

        [Fact]
        public void Command_mapper_preserves_folder_options_and_old_call_defaults()
        {
            var defaults = InsertPhotosSettingsCommandMapper.Map("", "", false, false, false, false, true, true, false, false, true, false, 2);
            Assert.Equal(1, defaults.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.CurrentFolderName, defaults.FolderTitleFormat);
            var explicitOptions = InsertPhotosSettingsCommandMapper.Map("", "", false, false, false, false, true, true, false, false, true, false, 2, 0, WordTools.Services.FolderTitleFormat.RelativePath);
            Assert.Equal(0, explicitOptions.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, explicitOptions.FolderTitleFormat);
        }

        private sealed class FakeUserStore : IInsertPhotosUserSettingsStore
        {
            public int SaveCount;
            public InsertPhotosUserSettings Saved;
            public InsertPhotosUserSettings Value = new InsertPhotosUserSettings { LastFolderPath = @"C:\keepme" };
            public InsertPhotosUserSettings Load() => Value;
            public void Save(InsertPhotosUserSettings v) { SaveCount++; Saved = v; Value = v; }
        }

        private sealed class FakeDocStore : IInsertPhotosDocumentSettingsStore
        {
            public int SaveCount;
            public object SavedDocument;
            public InsertPhotosDocumentSettings Saved;
            public InsertPhotosDocumentSettings Value = new InsertPhotosDocumentSettings { LastFolderPath = @"C:\keepdoc" };
            public InsertPhotosDocumentSettings Load(object document) => Value;
            public void Save(object document, InsertPhotosDocumentSettings v)
            {
                SaveCount++; SavedDocument = document; Saved = v; Value = v;
            }
        }

        private sealed class FakeSessionStore : IInsertPhotosSessionSettingsStore
        {
            public int SaveCount;
            public InsertPhotosSessionSettings Saved;
            public InsertPhotosSessionSettings Value = new InsertPhotosSessionSettings { ImagesPerRow = 2 };
            public InsertPhotosSessionSettings Load() => Value;
            public void Save(InsertPhotosSessionSettings v)
            {
                if (v.ImagesPerRow < 1 || v.ImagesPerRow > 4)
                    throw new System.ArgumentOutOfRangeException(nameof(v));
                SaveCount++; Saved = v;
            }
        }

        private static InsertPhotosSettingsSaveCommand Command(int perRow = 3, bool persistFolder = true, string folder = @"C:\new")
        {
            return new InsertPhotosSettingsSaveCommand
            {
                LastImageHeightCm = "4.0",
                PersistLastFolderPath = persistFolder,
                LastFolderPath = folder,
                NeedDescription = true,
                UseFilenameAsDescription = false,
                UseFolderNameAsDescription = false,
                RemoveFilenameNumberPrefix = true,
                IncludeRootImages = true,
                IncludeSubFolderImages = true,
                AutoNumbering = false,
                UseNativeNumbering = false,
                NumberAlignment = 2,
                NumberPosition = 1,
                ImagesPerRow = perRow,
            };
        }

        [Fact]
        public void Save_with_document_writes_document_user_and_session_once_each()
        {
            var user = new FakeUserStore();
            var doc = new FakeDocStore();
            var session = new FakeSessionStore();
            var service = new InsertPhotosSettingsService(user, doc, session);
            var docToken = new object();

            var result = service.SaveEffective(docToken, Command());

            Assert.Equal(1, doc.SaveCount);
            Assert.Equal(1, user.SaveCount);
            Assert.Equal(1, session.SaveCount);
            Assert.Same(docToken, doc.SavedDocument);
            Assert.True(result.Ok);
            Assert.Equal(1, result.DocumentWrites);
            Assert.Equal(1, result.UserWrites);
            Assert.Equal(1, result.SessionWrites);
        }

        [Fact]
        public void Save_without_document_updates_user_default_and_session_but_not_document()
        {
            var user = new FakeUserStore();
            var doc = new FakeDocStore();
            var session = new FakeSessionStore();
            var service = new InsertPhotosSettingsService(user, doc, session);

            var result = service.SaveEffective(null, Command(perRow: 2));

            Assert.Equal(0, doc.SaveCount);
            Assert.Equal(1, user.SaveCount);
            Assert.Equal(1, session.SaveCount);
            Assert.Equal(0, result.DocumentWrites);
            // 用户默认携带本次编辑后的文档级键值（复刻现有 SaveX 总写注册表的行为）
            Assert.True(user.Saved.NeedDescription);
            Assert.True(user.Saved.RemoveFilenameNumberPrefix);
        }

        [Fact]
        public void Save_preserves_existing_folder_when_persistence_not_requested()
        {
            var user = new FakeUserStore();
            var doc = new FakeDocStore();
            var service = new InsertPhotosSettingsService(user, doc, new FakeSessionStore());

            service.SaveEffective(new object(), Command(persistFolder: false, folder: null));

            // folder 未被本次命令持久化：用户/文档既有 folder 值必须保留，不被清空。
            Assert.Equal(@"C:\keepme", user.Saved.LastFolderPath);
            Assert.Equal(@"C:\keepdoc", doc.Saved.LastFolderPath);
        }

        [Fact]
        public void Session_out_of_range_is_rejected_and_reported_without_losing_other_writes()
        {
            var user = new FakeUserStore();
            var doc = new FakeDocStore();
            var session = new FakeSessionStore();
            var service = new InsertPhotosSettingsService(user, doc, session);

            var result = service.SaveEffective(null, Command(perRow: 0)); // 0 越界

            Assert.False(result.Ok);
            Assert.NotEmpty(result.Errors);
            Assert.Equal(1, user.SaveCount); // 其它作用域仍成功写入
        }

        [Fact]
        public void LoadEffective_with_document_projects_document_override()
        {
            var user = new FakeUserStore(); user.Value.LastImageHeightCm = "3.0";
            var doc = new FakeDocStore(); doc.Value.LastImageHeightCm = "9.9";
            var service = new InsertPhotosSettingsService(user, doc, new FakeSessionStore());

            var snap = service.LoadEffective(new object());

            Assert.Equal("9.9", snap.LastImageHeightCm);
            Assert.Equal(SettingSource.DocumentOverride, snap.LastImageHeightCmSource);
        }
    }
}
