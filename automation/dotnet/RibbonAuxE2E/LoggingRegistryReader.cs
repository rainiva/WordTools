using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Win32;
using WordTools.Services.Settings;

namespace RibbonAuxE2E
{
    /// <summary>
    /// RibbonAux 日志注册表只读器与快照恢复器。恢复语义：按 <see cref="RegistryValueSnapshot"/>
    /// 在 finally 中精确还原——键原本不存在则删除，存在则恢复原值与原类型；
    /// 禁止一律写回布尔 False 污染用户环境。路径参数化核心被 WordTools.Tests
    /// 以源码链接方式引用，在隔离测试键（Software\WordTools\Tests\&lt;run-id&gt;）下验证合同。
    /// </summary>
    internal static class LoggingRegistryReader
    {
        private const string RegistryPath = @"Software\WordTools";
        private const string DetailedKey = "EnableDetailedLogging";
        private const string BenchmarkKey = "EnableBenchmarkLogging";

        public static Dictionary<string, bool> ReadCurrent()
        {
            return new Dictionary<string, bool>
            {
                ["detailed_logging"] = ReadBool(DetailedKey),
                ["benchmark_logging"] = ReadBool(BenchmarkKey),
            };
        }

        public static Dictionary<string, RegistryValueSnapshot> CaptureSnapshot()
        {
            return new Dictionary<string, RegistryValueSnapshot>
            {
                [DetailedKey] = CaptureValue(RegistryPath, DetailedKey),
                [BenchmarkKey] = CaptureValue(RegistryPath, BenchmarkKey),
            };
        }

        public static void RestoreSnapshot(Dictionary<string, RegistryValueSnapshot> snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            foreach (var pair in snapshot)
            {
                RestoreValue(RegistryPath, pair.Key, pair.Value);
            }
        }

        internal static RegistryValueSnapshot CaptureValue(string subKeyPath, string valueName)
        {
            using (var key = Registry.CurrentUser.OpenSubKey(subKeyPath))
            {
                if (key == null || Array.IndexOf(key.GetValueNames(), valueName) < 0)
                {
                    return new RegistryValueSnapshot { Exists = false };
                }

                return new RegistryValueSnapshot
                {
                    Exists = true,
                    Value = key.GetValue(valueName, null, RegistryValueOptions.DoNotExpandEnvironmentNames),
                    Kind = key.GetValueKind(valueName),
                };
            }
        }

        internal static void RestoreValue(string subKeyPath, string valueName, RegistryValueSnapshot snapshot)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(subKeyPath, writable: true))
                {
                    if (key == null)
                    {
                        return;
                    }

                    if (!snapshot.Exists)
                    {
                        key.DeleteValue(valueName, throwOnMissingValue: false);
                        return;
                    }

                    if (snapshot.Kind == RegistryValueKind.Unknown)
                    {
                        key.SetValue(valueName, snapshot.Value);
                    }
                    else
                    {
                        key.SetValue(valueName, snapshot.Value, snapshot.Kind);
                    }
                }
            }
            catch (Exception ex)
            {
                // 自动化收尾恢复失败不得掩盖测试主结果（禁止上抛），但必须留诊断痕迹，
                // 否则用户真实注册表恢复失败不可追查。
                Debug.WriteLine($"[LoggingRegistryReader] RestoreValue {subKeyPath}\\{valueName} failed: {ex.Message}");
            }
        }

        private static bool ReadBool(string keyName)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(RegistryPath))
                {
                    var raw = key?.GetValue(keyName, "False")?.ToString();
                    return string.Equals(raw, "True", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(raw, "1", StringComparison.OrdinalIgnoreCase);
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
