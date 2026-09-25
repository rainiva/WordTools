using System;
using System.Diagnostics;
using Microsoft.Win32;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// <see cref="IRegistryValueStore"/> 的 HKCU 生产适配器。
    /// 读取保持原「宽容返回 fallback」行为（注册表损坏时窗体仍可打开，诊断走 Debug）；
    /// 写入失败一律抛给调用方，由 store 转 <see cref="SettingsWriteException"/>——
    /// 本适配器禁止吞写异常造成伪成功（Task 1 根因修复点）。
    /// 集成测试可注入 <c>Software\WordTools\Tests\&lt;run-id&gt;</c> 隔离路径。
    /// </summary>
    public sealed class CurrentUserRegistryValueStore : IRegistryValueStore
    {
        public const string ProductionSubKey = @"Software\WordTools";

        private readonly string _subKeyPath;

        public CurrentUserRegistryValueStore(string subKeyPath = ProductionSubKey)
        {
            _subKeyPath = subKeyPath ?? throw new ArgumentNullException(nameof(subKeyPath));
        }

        public object Read(string name, object fallback)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(_subKeyPath))
                {
                    if (key == null) return fallback;
                    var value = key.GetValue(name, fallback);
                    return value ?? fallback;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[CurrentUserRegistryValueStore] Read {name} error: {ex.Message}");
                return fallback;
            }
        }

        public void Write(string name, object value, RegistryValueKind kind)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(_subKeyPath))
            {
                if (key == null)
                {
                    throw new InvalidOperationException($"无法创建注册表子键 HKCU\\{_subKeyPath}。");
                }

                key.SetValue(name, value, kind);
            }
        }
    }
}
