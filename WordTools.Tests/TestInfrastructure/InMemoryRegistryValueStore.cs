using System;
using System.Collections.Generic;
using Microsoft.Win32;
using WordTools.Services.Settings;

namespace WordTools.Tests.TestInfrastructure
{
    /// <summary>
    /// <see cref="IRegistryValueStore"/> 的内存实现：默认注册表相关测试一律用它，
    /// 不触碰真实 HKCU（隔离门禁）。设置 <see cref="WriteFailure"/> 后每次 Write 抛出，
    /// 用于模拟权限拒绝等写入故障。
    /// </summary>
    public sealed class InMemoryRegistryValueStore : IRegistryValueStore
    {
        private readonly Dictionary<string, object> _values =
            new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

        /// <summary>非 null 时 <see cref="Write"/> 原样抛出该异常（模拟 HKCU 写失败）。</summary>
        public Exception WriteFailure { get; set; }

        public IReadOnlyDictionary<string, object> Values => _values;

        public object Read(string name, object fallback)
        {
            return _values.TryGetValue(name, out var value) ? value : fallback;
        }

        public void Write(string name, object value, RegistryValueKind kind)
        {
            if (WriteFailure != null)
            {
                throw WriteFailure;
            }

            _values[name] = value;
        }
    }
}
