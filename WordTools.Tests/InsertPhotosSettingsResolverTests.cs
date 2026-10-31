using System.Collections.Generic;
using WordTools.Services.Settings;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// Task 4：逐键作用域与冲突规则的纯解析合同测试（RED 先行）。
    /// 严格复刻现有 <c>ConfigService</c> 的可观察语义（见治理基线 BLK-02）：
    /// - 回退用户默认：图片高度、最后目录（非空判定）。
    /// - 传文档时只读文档值、缺失用键默认（不回退注册表）：描述系列默认 false、包含范围默认 true。
    /// - 用户级（无文档维度）：自动编号、原生编号、编号对齐、编号位置。
    /// - 会话级：每行图片数。
    /// </summary>
    public class InsertPhotosSettingsResolverTests
    {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Missing_document_folder_options_do_not_inherit_deeper_user_scan(bool hasDocument)
        {
            var user = new InsertPhotosUserSettings
            {
                FolderMaxDepth = 0,
                FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath,
            };
            var snapshot = InsertPhotosSettingsResolver.Resolve(hasDocument, new InsertPhotosDocumentSettings(), user, Session());
            Assert.Equal(hasDocument ? 1 : 0, snapshot.FolderMaxDepth);
            Assert.Equal(hasDocument ? WordTools.Services.FolderTitleFormat.CurrentFolderName : WordTools.Services.FolderTitleFormat.RelativePath, snapshot.FolderTitleFormat);
            Assert.Equal(hasDocument ? SettingSource.KeyDefault : SettingSource.UserDefault, snapshot.FolderMaxDepthSource);
            Assert.Equal(hasDocument ? SettingSource.KeyDefault : SettingSource.UserDefault, snapshot.FolderTitleFormatSource);
        }

        [Fact]
        public void Document_folder_options_override_user_values()
        {
            var document = new InsertPhotosDocumentSettings
            {
                FolderMaxDepth = 2,
                FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath,
            };
            var snapshot = InsertPhotosSettingsResolver.Resolve(true, document, User(), Session());
            Assert.Equal(2, snapshot.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, snapshot.FolderTitleFormat);
            Assert.Equal(SettingSource.DocumentOverride, snapshot.FolderMaxDepthSource);
            Assert.Equal(SettingSource.DocumentOverride, snapshot.FolderTitleFormatSource);
        }

        private static InsertPhotosUserSettings User() => new InsertPhotosUserSettings();
        private static InsertPhotosSessionSettings Session(int perRow = 2) => new InsertPhotosSessionSettings { ImagesPerRow = perRow };

        // ---------- 图片高度：文档存在(含显式空)优先，缺失回退用户 ----------

        [Fact]
        public void Height_document_override_wins_over_user()
        {
            var doc = new InsertPhotosDocumentSettings { LastImageHeightCm = "5.5" };
            var user = User(); user.LastImageHeightCm = "3.0";

            var snap = InsertPhotosSettingsResolver.Resolve(true, doc, user, Session());

            Assert.Equal("5.5", snap.LastImageHeightCm);
            Assert.Equal(SettingSource.DocumentOverride, snap.LastImageHeightCmSource);
        }

        [Fact]
        public void Height_explicit_empty_in_document_blocks_fallback()
        {
            // 文档显式保存的空值（store 已把 __EMPTY__ 映射为空串且视为“存在”）必须阻止回退。
            var doc = new InsertPhotosDocumentSettings { LastImageHeightCm = "" };
            var user = User(); user.LastImageHeightCm = "3.0";

            var snap = InsertPhotosSettingsResolver.Resolve(true, doc, user, Session());

            Assert.Equal("", snap.LastImageHeightCm);
            Assert.Equal(SettingSource.DocumentOverride, snap.LastImageHeightCmSource);
        }

        [Fact]
        public void Height_missing_in_document_falls_back_to_user()
        {
            var doc = new InsertPhotosDocumentSettings { LastImageHeightCm = null };
            var user = User(); user.LastImageHeightCm = "3.0";

            var snap = InsertPhotosSettingsResolver.Resolve(true, doc, user, Session());

            Assert.Equal("3.0", snap.LastImageHeightCm);
            Assert.Equal(SettingSource.UserDefault, snap.LastImageHeightCmSource);
        }

        // ---------- 最后目录：文档非空优先，否则回退用户 ----------

        [Fact]
        public void Folder_document_nonempty_wins_and_empty_falls_back()
        {
            var user = User(); user.LastFolderPath = @"C:\user";

            var withDoc = InsertPhotosSettingsResolver.Resolve(true,
                new InsertPhotosDocumentSettings { LastFolderPath = @"C:\doc" }, user, Session());
            Assert.Equal(@"C:\doc", withDoc.LastFolderPath);
            Assert.Equal(SettingSource.DocumentOverride, withDoc.LastFolderPathSource);

            var emptyDoc = InsertPhotosSettingsResolver.Resolve(true,
                new InsertPhotosDocumentSettings { LastFolderPath = "" }, user, Session());
            Assert.Equal(@"C:\user", emptyDoc.LastFolderPath);
            Assert.Equal(SettingSource.UserDefault, emptyDoc.LastFolderPathSource);
        }

        // ---------- 描述系列布尔：传文档只读文档值，缺失用键默认 false，不回退用户 ----------

        [Theory]
        [InlineData(true, false)]  // hasDoc, docAbsent -> false(KeyDefault)
        [InlineData(false, false)] // noDoc + user false
        public void NeedDescription_absent_document_property_does_not_fall_back_to_user(
            bool hasDoc, bool userValue)
        {
            var user = User(); user.NeedDescription = userValue;
            var doc = new InsertPhotosDocumentSettings { NeedDescription = null };

            var snap = InsertPhotosSettingsResolver.Resolve(hasDoc, hasDoc ? doc : null, user, Session());

            Assert.False(snap.NeedDescription);
            Assert.Equal(hasDoc ? SettingSource.KeyDefault : SettingSource.UserDefault, snap.NeedDescriptionSource);
        }

        [Fact]
        public void NeedDescription_user_true_used_only_when_no_document()
        {
            var user = User(); user.NeedDescription = true;

            var snap = InsertPhotosSettingsResolver.Resolve(false, null, user, Session());

            Assert.True(snap.NeedDescription);
            Assert.Equal(SettingSource.UserDefault, snap.NeedDescriptionSource);
        }

        [Fact]
        public void RemovePrefix_true_in_document_overrides()
        {
            var user = User(); user.RemoveFilenameNumberPrefix = false;
            var doc = new InsertPhotosDocumentSettings { RemoveFilenameNumberPrefix = true };

            var snap = InsertPhotosSettingsResolver.Resolve(true, doc, user, Session());

            Assert.True(snap.RemoveFilenameNumberPrefix);
            Assert.Equal(SettingSource.DocumentOverride, snap.RemoveFilenameNumberPrefixSource);
        }

        // ---------- 包含范围布尔：键默认 true ----------

        [Fact]
        public void IncludeRoot_absent_document_property_defaults_true()
        {
            var doc = new InsertPhotosDocumentSettings { IncludeRootImages = null, IncludeSubFolderImages = null };
            var user = User(); user.IncludeRootImages = false; user.IncludeSubFolderImages = false;

            var snap = InsertPhotosSettingsResolver.Resolve(true, doc, user, Session());

            Assert.True(snap.IncludeRootImages);
            Assert.Equal(SettingSource.KeyDefault, snap.IncludeRootImagesSource);
            Assert.True(snap.IncludeSubFolderImages);
            Assert.Equal(SettingSource.KeyDefault, snap.IncludeSubFolderImagesSource);
        }

        [Fact]
        public void IncludeRoot_explicit_false_in_document_is_honored()
        {
            var doc = new InsertPhotosDocumentSettings { IncludeRootImages = false };
            var snap = InsertPhotosSettingsResolver.Resolve(true, doc, User(), Session());

            Assert.False(snap.IncludeRootImages);
            Assert.Equal(SettingSource.DocumentOverride, snap.IncludeRootImagesSource);
        }

        // ---------- 用户级编号键：无文档维度 ----------

        [Fact]
        public void Numbering_user_keys_ignore_document_entirely()
        {
            var user = User();
            user.AutoNumbering = true; user.UseNativeNumbering = true;
            user.NumberAlignment = 1; user.NumberPosition = 2;
            var doc = new InsertPhotosDocumentSettings { NeedDescription = true }; // 文档里有属性也应被编号键忽略

            var withDoc = InsertPhotosSettingsResolver.Resolve(true, doc, user, Session());
            var noDoc = InsertPhotosSettingsResolver.Resolve(false, null, user, Session());

            foreach (var snap in new[] { withDoc, noDoc })
            {
                Assert.True(snap.AutoNumbering);
                Assert.True(snap.UseNativeNumbering);
                Assert.Equal(1, snap.NumberAlignment);
                Assert.Equal(2, snap.NumberPosition);
            }
        }

        // ---------- 会话级：每行图片数 ----------

        [Fact]
        public void ImagesPerRow_comes_from_session_regardless_of_document()
        {
            var snap = InsertPhotosSettingsResolver.Resolve(true,
                new InsertPhotosDocumentSettings(), User(), Session(perRow: 4));
            Assert.Equal(4, snap.ImagesPerRow);
        }
    }
}
