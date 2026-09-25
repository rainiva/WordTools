using System;
using Microsoft.Win32;
using RibbonAuxE2E;
using WordTools.Services.Settings;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// RibbonAux E2E 恢复语义合同（Task 1 第四组）：finally 中必须按快照精确恢复——
    /// 键原本不存在则删除、存在则恢复原值与原类型，禁止一律写回布尔 False 污染用户环境。
    /// 由 <see cref="RegistryIntegrationFactAttribute"/> 显式门控，只写
    /// <c>Software\WordTools\Tests\&lt;run-id&gt;</c> 并整树清理。
    /// 被测实现链接自 <c>automation/dotnet/RibbonAuxE2E/LoggingRegistryReader.cs</c>。
    /// </summary>
    public class LoggingRegistrySnapshotRestoreTests
    {
        private static string NewIsolatedPath() => @"Software\WordTools\Tests\" + Guid.NewGuid().ToString("N");

        private static void WriteRaw(string subKey, string name, object value, RegistryValueKind kind)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(subKey))
            {
                key.SetValue(name, value, kind);
            }
        }

        [RegistryIntegrationFact]
        public void Restore_deletes_value_that_did_not_exist_before_capture()
        {
            string path = NewIsolatedPath();
            try
            {
                RegistryValueSnapshot snapshot = LoggingRegistryReader.CaptureValue(path, "EnableDetailedLogging");
                Assert.False(snapshot.Exists);

                WriteRaw(path, "EnableDetailedLogging", "True", RegistryValueKind.String);

                LoggingRegistryReader.RestoreValue(path, "EnableDetailedLogging", snapshot);

                using (var key = Registry.CurrentUser.OpenSubKey(path))
                {
                    Assert.DoesNotContain("EnableDetailedLogging", key.GetValueNames());
                }
            }
            finally
            {
                Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
            }
        }

        [RegistryIntegrationFact]
        public void Restore_recovers_original_string_value_not_flattened_boolean()
        {
            string path = NewIsolatedPath();
            try
            {
                WriteRaw(path, "EnableBenchmarkLogging", "legacy-text", RegistryValueKind.String);
                var snapshot = LoggingRegistryReader.CaptureValue(path, "EnableBenchmarkLogging");

                WriteRaw(path, "EnableBenchmarkLogging", "False", RegistryValueKind.String);
                LoggingRegistryReader.RestoreValue(path, "EnableBenchmarkLogging", snapshot);

                using (var key = Registry.CurrentUser.OpenSubKey(path))
                {
                    Assert.Equal("legacy-text", key.GetValue("EnableBenchmarkLogging"));
                    Assert.Equal(RegistryValueKind.String, key.GetValueKind("EnableBenchmarkLogging"));
                }
            }
            finally
            {
                Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
            }
        }

        [RegistryIntegrationFact]
        public void Restore_recovers_original_value_kind()
        {
            string path = NewIsolatedPath();
            try
            {
                WriteRaw(path, "EnableDetailedLogging", 42, RegistryValueKind.DWord);
                var snapshot = LoggingRegistryReader.CaptureValue(path, "EnableDetailedLogging");
                Assert.True(snapshot.Exists);
                Assert.Equal(RegistryValueKind.DWord, snapshot.Kind);

                WriteRaw(path, "EnableDetailedLogging", "True", RegistryValueKind.String);
                LoggingRegistryReader.RestoreValue(path, "EnableDetailedLogging", snapshot);

                using (var key = Registry.CurrentUser.OpenSubKey(path))
                {
                    Assert.Equal(42, key.GetValue("EnableDetailedLogging"));
                    Assert.Equal(RegistryValueKind.DWord, key.GetValueKind("EnableDetailedLogging"));
                }
            }
            finally
            {
                Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
            }
        }
    }
}
