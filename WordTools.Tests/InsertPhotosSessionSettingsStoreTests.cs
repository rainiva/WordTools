using System;
using WordTools.Services.Settings;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 每行图片数会话所有者（<see cref="InsertPhotosSessionSettingsStore"/>）行为契约。
    /// 取代原 <c>ConfigService</c> 的同名测试：会话值仅存内存，绝不落注册表，进程重启即恢复默认 2。
    /// 本类完全不触碰 HKCU——「忽略遗留注册表键」的合同由「store 无任何注册表依赖」结构性保证，
    /// 不需要（也不允许）再向生产键写遗留值来证明。
    /// </summary>
    public class InsertPhotosSessionSettingsStoreTests
    {
        [Fact]
        public void New_store_defaults_to_two()
        {
            var store = new InsertPhotosSessionSettingsStore();

            Assert.Equal(2, store.Load().ImagesPerRow);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Save_keeps_supported_values_only_in_memory(int value)
        {
            var store = new InsertPhotosSessionSettingsStore();

            store.Save(new InsertPhotosSessionSettings { ImagesPerRow = value });

            Assert.Equal(value, store.Load().ImagesPerRow);
        }

        [Fact]
        public void Fresh_store_models_word_restart_and_restores_two()
        {
            var store = new InsertPhotosSessionSettingsStore();
            store.Save(new InsertPhotosSessionSettings { ImagesPerRow = 4 });

            var restarted = new InsertPhotosSessionSettingsStore();

            Assert.Equal(2, restarted.Load().ImagesPerRow);
        }

        [Fact]
        public void Load_returns_a_copy_so_callers_cannot_mutate_session_state()
        {
            var store = new InsertPhotosSessionSettingsStore();

            var probe = store.Load();
            probe.ImagesPerRow = 4;

            Assert.Equal(2, store.Load().ImagesPerRow);
        }

        [Fact]
        public void Document_open_reset_restores_two_in_the_existing_store()
        {
            var store = new InsertPhotosSessionSettingsStore();
            store.Save(new InsertPhotosSessionSettings { ImagesPerRow = 4 });
            store.Reset();
            Assert.Equal(2, store.Load().ImagesPerRow);
            store.Save(new InsertPhotosSessionSettings { ImagesPerRow = 3 });
            Assert.Equal(3, store.Load().ImagesPerRow);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(5)]
        [InlineData(-3)]
        public void Save_rejects_unsupported_values_without_changing_state(int value)
        {
            var store = new InsertPhotosSessionSettingsStore();

            Assert.Throws<ArgumentOutOfRangeException>(
                () => store.Save(new InsertPhotosSessionSettings { ImagesPerRow = value }));
            Assert.Equal(2, store.Load().ImagesPerRow);
        }
    }
}
