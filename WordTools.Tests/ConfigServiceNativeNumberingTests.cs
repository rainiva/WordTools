using Microsoft.Win32;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class ConfigServiceNativeNumberingTests
    {
        private const string RegistryPath = @"Software\WordTools";
        private const string KeyName = "UseNativeNumbering";

        [Fact]
        public void GetUseNativeNumbering_defaults_to_false()
        {
            DeleteNativeNumberingKey();
            try
            {
                Assert.False(ConfigService.GetUseNativeNumbering());
            }
            finally
            {
                DeleteNativeNumberingKey();
            }
        }

        [Fact]
        public void SaveUseNativeNumbering_persists_value()
        {
            DeleteNativeNumberingKey();
            try
            {
                ConfigService.SaveUseNativeNumbering(true);
                Assert.True(ConfigService.GetUseNativeNumbering());
            }
            finally
            {
                DeleteNativeNumberingKey();
            }
        }

        private static void DeleteNativeNumberingKey()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RegistryPath, writable: true))
            {
                key?.DeleteValue(KeyName, throwOnMissingValue: false);
            }
        }
    }
}
