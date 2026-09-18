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
        public void New_word_session_defaults_to_two_and_ignores_old_registry_value()
        {
            DeleteKey();
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(RegistryPath))
                {
                    key?.SetValue(KeyName, "4");
                }

                ConfigService.ResetImagesPerRowForSession();

                Assert.Equal(2, ConfigService.GetImagesPerRow());
            }
            finally
            {
                ConfigService.ResetImagesPerRowForSession();
                DeleteKey();
            }
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void SaveImagesPerRow_keeps_supported_values_only_in_current_session(int value)
        {
            DeleteKey();
            try
            {
                ConfigService.ResetImagesPerRowForSession();
                ConfigService.SaveImagesPerRow(value);

                Assert.Equal(value, ConfigService.GetImagesPerRow());
                using (var key = Registry.CurrentUser.OpenSubKey(RegistryPath))
                {
                    Assert.True(key == null || Array.IndexOf(key.GetValueNames(), KeyName) < 0);
                }
            }
            finally
            {
                ConfigService.ResetImagesPerRowForSession();
                DeleteKey();
            }
        }

        [Fact]
        public void ResetImagesPerRowForSession_restores_two()
        {
            try
            {
                ConfigService.SaveImagesPerRow(4);

                ConfigService.ResetImagesPerRowForSession();

                Assert.Equal(2, ConfigService.GetImagesPerRow());
            }
            finally
            {
                ConfigService.ResetImagesPerRowForSession();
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
                ConfigService.ResetImagesPerRowForSession();
                Assert.Throws<ArgumentOutOfRangeException>(() => ConfigService.SaveImagesPerRow(value));
                Assert.Equal(2, ConfigService.GetImagesPerRow());
            }
            finally
            {
                ConfigService.ResetImagesPerRowForSession();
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
