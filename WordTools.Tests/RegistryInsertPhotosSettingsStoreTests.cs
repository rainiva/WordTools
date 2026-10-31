using System;
using Microsoft.Win32;
using WordTools.Services.Settings;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 用户级注册表 store（<see cref="RegistryInsertPhotosSettingsStore"/>）逐键持久化契约。
    /// 默认测试只走 <see cref="InMemoryRegistryValueStore"/> 内存端口，绝不触碰生产 HKCU；
    /// 真实适配器（<see cref="CurrentUserRegistryValueStore"/>）由显式
    /// <see cref="RegistryIntegrationFactAttribute"/> 用例覆盖，且只写隔离测试键并在 finally 清理。
    /// </summary>
    public class RegistryInsertPhotosSettingsStoreTests
    {
        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        public void Folder_options_round_trip_through_registry_port(int depth)
        {
            var store = new RegistryInsertPhotosSettingsStore(new InMemoryRegistryValueStore());
            store.Save(new InsertPhotosUserSettings
            {
                FolderMaxDepth = depth,
                FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath,
            });
            var loaded = store.Load();
            Assert.Equal(depth, loaded.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, loaded.FolderTitleFormat);
        }

        [Theory]
        [InlineData("-1", "9")]
        [InlineData("4", "invalid")]
        [InlineData("invalid", "-1")]
        public void Invalid_persisted_folder_options_use_compatible_defaults(string depth, string title)
        {
            var port = new InMemoryRegistryValueStore();
            port.Write("FolderMaxDepth", depth, RegistryValueKind.String);
            port.Write("FolderTitleFormat", title, RegistryValueKind.String);
            var loaded = new RegistryInsertPhotosSettingsStore(port).Load();
            Assert.Equal(1, loaded.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.CurrentFolderName, loaded.FolderTitleFormat);
        }

        [Fact]
        public void Load_returns_documented_defaults_when_port_is_empty()
        {
            var store = new RegistryInsertPhotosSettingsStore(new InMemoryRegistryValueStore());

            var value = store.Load();

            Assert.Equal("", value.LastImageHeightCm);
            Assert.Equal("", value.LastFolderPath);
            Assert.False(value.NeedDescription);
            Assert.False(value.UseFilenameAsDescription);
            Assert.False(value.UseFolderNameAsDescription);
            Assert.False(value.RemoveFilenameNumberPrefix);
            Assert.True(value.IncludeRootImages);
            Assert.True(value.IncludeSubFolderImages);
            Assert.Equal(1, value.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.CurrentFolderName, value.FolderTitleFormat);
            Assert.False(value.AutoNumbering);
            Assert.False(value.UseNativeNumbering);
            Assert.Equal(2, value.NumberAlignment);
            Assert.Equal(1, value.NumberPosition);
        }

        [Fact]
        public void Save_then_Load_round_trips_over_shared_port_without_touching_hkcu()
        {
            var port = new InMemoryRegistryValueStore();
            var store = new RegistryInsertPhotosSettingsStore(port);
            var value = new InsertPhotosUserSettings
            {
                LastImageHeightCm = "4.5",
                LastFolderPath = @"D:\图",
                NeedDescription = true,
                UseFilenameAsDescription = true,
                UseFolderNameAsDescription = false,
                RemoveFilenameNumberPrefix = true,
                IncludeRootImages = false,
                IncludeSubFolderImages = true,
                AutoNumbering = true,
                UseNativeNumbering = true,
                NumberAlignment = 1,
                NumberPosition = 2,
            };

            store.Save(value);
            var reloaded = new RegistryInsertPhotosSettingsStore(port).Load();

            Assert.Equal("4.5", reloaded.LastImageHeightCm);
            Assert.Equal(@"D:\图", reloaded.LastFolderPath);
            Assert.True(reloaded.NeedDescription);
            Assert.True(reloaded.UseFilenameAsDescription);
            Assert.False(reloaded.UseFolderNameAsDescription);
            Assert.True(reloaded.RemoveFilenameNumberPrefix);
            Assert.False(reloaded.IncludeRootImages);
            Assert.True(reloaded.IncludeSubFolderImages);
            Assert.True(reloaded.AutoNumbering);
            Assert.True(reloaded.UseNativeNumbering);
            Assert.Equal(1, reloaded.NumberAlignment);
            Assert.Equal(2, reloaded.NumberPosition);
        }

        [Fact]
        public void Empty_height_is_persisted_with_legacy_empty_sentinel_key_value()
        {
            var port = new InMemoryRegistryValueStore();
            var store = new RegistryInsertPhotosSettingsStore(port);

            store.Save(new InsertPhotosUserSettings { LastImageHeightCm = "" });

            Assert.Equal("__EMPTY__", port.Values["LastImageHeightCM"]);
            Assert.Equal("", store.Load().LastImageHeightCm);
        }

        [Fact]
        public void Booleans_are_persisted_as_legacy_true_false_strings()
        {
            var port = new InMemoryRegistryValueStore();
            var store = new RegistryInsertPhotosSettingsStore(port);

            store.Save(new InsertPhotosUserSettings { NeedDescription = true, AutoNumbering = false });

            Assert.Equal("True", port.Values["NeedDescription"]);
            Assert.Equal("False", port.Values["AutoNumbering"]);
        }

        [Fact]
        public void UseNativeNumbering_round_trips_over_in_memory_port()
        {
            var port = new InMemoryRegistryValueStore();
            var store = new RegistryInsertPhotosSettingsStore(port);
            var current = store.Load();
            current.UseNativeNumbering = true;

            store.Save(current);

            Assert.True(new RegistryInsertPhotosSettingsStore(port).Load().UseNativeNumbering);
        }

        [Fact]
        public void RemoveFilenameNumberPrefix_round_trips_over_in_memory_port()
        {
            var port = new InMemoryRegistryValueStore();
            var store = new RegistryInsertPhotosSettingsStore(port);
            var current = store.Load();
            current.RemoveFilenameNumberPrefix = true;

            store.Save(current);

            Assert.True(new RegistryInsertPhotosSettingsStore(port).Load().RemoveFilenameNumberPrefix);
        }

        [Theory]
        [InlineData("1", 1, 1)]  // 显式 1：左对齐 + 序号在描述后（position 非 2 回落 1）
        [InlineData("9", 2, 1)]  // 非法值：对齐回落居右，位置回落描述前
        public void Alignment_and_position_use_legacy_compatible_parsing(string alignmentRaw, int expectedAlignment, int expectedPosition)
        {
            var port = new InMemoryRegistryValueStore();
            port.Write("NumberAlignment", alignmentRaw, RegistryValueKind.String);
            port.Write("NumberPosition", alignmentRaw, RegistryValueKind.String);

            var value = new RegistryInsertPhotosSettingsStore(port).Load();

            Assert.Equal(expectedAlignment, value.NumberAlignment);
            Assert.Equal(expectedPosition, value.NumberPosition);
        }

        /// <summary>
        /// 显式 HKCU 集成用例：验证真实适配器对生产键名/字符串写法的磁盘契约。
        /// 仅写 <c>Software\WordTools\Tests\&lt;run-id&gt;</c>，finally 整树删除，可恢复、无污染。
        /// </summary>
        [RegistryIntegrationFact]
        public void CurrentUser_adapter_round_trips_store_over_isolated_hkcu_test_key()
        {
            string testPath = @"Software\WordTools\Tests\" + Guid.NewGuid().ToString("N");
            try
            {
                var store = new RegistryInsertPhotosSettingsStore(new CurrentUserRegistryValueStore(testPath));
                var value = store.Load();
                value.UseNativeNumbering = true;
                value.LastImageHeightCm = "3.2";
                value.NumberAlignment = 1;

                store.Save(value);
                var reloaded = new RegistryInsertPhotosSettingsStore(new CurrentUserRegistryValueStore(testPath)).Load();

                Assert.True(reloaded.UseNativeNumbering);
                Assert.Equal("3.2", reloaded.LastImageHeightCm);
                Assert.Equal(1, reloaded.NumberAlignment);

                using (var key = Registry.CurrentUser.OpenSubKey(testPath))
                {
                    Assert.NotNull(key);
                    Assert.Equal("True", key.GetValue("UseNativeNumbering"));
                    Assert.Equal(RegistryValueKind.String, key.GetValueKind("UseNativeNumbering"));
                }
            }
            finally
            {
                Registry.CurrentUser.DeleteSubKeyTree(testPath, throwOnMissingSubKey: false);
            }
        }
    }
}
