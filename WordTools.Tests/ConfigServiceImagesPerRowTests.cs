using System;
using Microsoft.Win32;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class ConfigServiceImagesPerRowTests
    {
        private const string RegistryPath = @"Software\WordTools";
        private const string KeyName = "ImagesPerRow";

        [Fact]
        public void GetImagesPerRow_defaults_to_two_when_missing()
        {
            DeleteKey();
            try
            {
                Assert.Equal(2, ConfigService.GetImagesPerRowFromRegistry());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void SaveImagesPerRow_persists_supported_values(int value)
        {
            DeleteKey();
            try
            {
                ConfigService.SaveImagesPerRowToRegistry(value);
                Assert.Equal(value, ConfigService.GetImagesPerRowFromRegistry());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Theory]
        [InlineData("0")]
        [InlineData("5")]
        [InlineData("-1")]
        [InlineData("abc")]
        [InlineData("")]
        public void GetImagesPerRow_falls_back_to_two_for_invalid_registry_values(string stored)
        {
            DeleteKey();
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(RegistryPath))
                {
                    key?.SetValue(KeyName, stored);
                }

                Assert.Equal(2, ConfigService.GetImagesPerRowFromRegistry());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Theory]
        [InlineData(0)]
        [InlineData(5)]
        [InlineData(-3)]
        public void SaveImagesPerRow_rejects_unsupported_values(int value)
        {
            DeleteKey();
            try
            {
                Assert.Throws<ArgumentOutOfRangeException>(() => ConfigService.SaveImagesPerRow(value));
                Assert.Equal(2, ConfigService.GetImagesPerRowFromRegistry());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Fact]
        public void SaveImagesPerRow_accepts_valid_value_through_public_api()
        {
            DeleteKey();
            try
            {
                ConfigService.SaveImagesPerRow(3);
                Assert.Equal(3, ConfigService.GetImagesPerRow());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Fact]
        public void Continuation_flag_is_not_persisted()
        {
            // 规格 D9：只持久化每行图片数；接续开关不得出现在配置键集合中。
            DeleteKey();
            try
            {
                ConfigService.SaveImagesPerRow(4);

                using (var key = Registry.CurrentUser.OpenSubKey(RegistryPath))
                {
                    Assert.NotNull(key);
                    Assert.DoesNotContain("ContinueFromCursor", key.GetValueNames());
                }
            }
            finally
            {
                DeleteKey();
            }
        }

        private static void DeleteKey()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RegistryPath, writable: true))
            {
                key?.DeleteValue(KeyName, throwOnMissingValue: false);
            }
        }
    }
}
