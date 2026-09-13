using Microsoft.Win32;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class ConfigServiceRemoveFilenameNumberPrefixTests
    {
        private const string RegistryPath = @"Software\WordTools";
        private const string KeyName = "RemoveFilenameNumberPrefix";

        [Fact]
        public void GetRemoveFilenameNumberPrefix_defaults_to_false()
        {
            DeleteKey();
            try
            {
                Assert.False(ConfigService.GetRemoveFilenameNumberPrefixFromRegistry());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Fact]
        public void SaveRemoveFilenameNumberPrefix_persists_value()
        {
            DeleteKey();
            try
            {
                ConfigService.SaveRemoveFilenameNumberPrefixToRegistry(true);
                Assert.True(ConfigService.GetRemoveFilenameNumberPrefixFromRegistry());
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
