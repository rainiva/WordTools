using Microsoft.Win32;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 可注入注册表值端口：一个读者（store 内部）+ 多个持有者经 store 写入。
    /// 单元测试注入内存实现，绝不触碰真实 HKCU；生产实现为
    /// <see cref="CurrentUserRegistryValueStore"/>。写失败必须抛给调用方，禁止端口层吞异常。
    /// </summary>
    public interface IRegistryValueStore
    {
        /// <summary>读取值；键或子键缺失时返回 <paramref name="fallback"/>。</summary>
        object Read(string name, object fallback);

        /// <summary>按显式类型写入值；失败时向调用方抛异常（由 store 转结构化错误）。</summary>
        void Write(string name, object value, RegistryValueKind kind);
    }

    /// <summary>
    /// 注册表值精确快照：区分「不存在」「存在且为何种类型、何值」。
    /// RibbonAux E2E 的 finally 恢复必须基于该快照精确还原，禁止一律写回布尔 False。
    /// </summary>
    public sealed class RegistryValueSnapshot
    {
        public bool Exists { get; set; }
        public object Value { get; set; }
        public RegistryValueKind Kind { get; set; }
    }
}
