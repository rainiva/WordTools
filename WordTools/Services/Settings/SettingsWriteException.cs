using System;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 设置写入的结构化失败：作用域（user/document/logging）+ 键名 + 原始异常。
    /// 所有 writer 禁止捕获后只写 Debug；异常消息携带内层消息，保证用例结果里可见原始失败原因。
    /// </summary>
    public sealed class SettingsWriteException : Exception
    {
        public string Scope { get; }
        public string Key { get; }

        public SettingsWriteException(string scope, string key, Exception inner)
            : base($"{scope} setting write failed: {key} ({inner?.Message})", inner)
        {
            Scope = scope;
            Key = key;
        }
    }
}
