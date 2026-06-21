using System;
using System.Collections.Generic;
using Microsoft.Win32;

namespace RibbonAuxE2E
{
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

        public static void SaveSnapshot(Dictionary<string, bool> snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            WriteBool(DetailedKey, snapshot.TryGetValue("detailed_logging", out var detailed) && detailed);
            WriteBool(BenchmarkKey, snapshot.TryGetValue("benchmark_logging", out var benchmark) && benchmark);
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

        private static void WriteBool(string keyName, bool value)
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(RegistryPath))
                {
                    key?.SetValue(keyName, value ? "True" : "False");
                }
            }
            catch
            {
            }
        }
    }
}
