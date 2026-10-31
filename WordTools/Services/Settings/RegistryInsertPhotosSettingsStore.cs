using System;
using Microsoft.Win32;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 用户级插图默认值的唯一写入者（INV-WRITER）。独占 <c>HKCU\Software\WordTools</c> 中的插图键，
    /// 保留既有键名与兼容解析（含图片高度 <c>__EMPTY__</c> 哨兵），不做无关迁移。
    /// 注册表访问经 <see cref="IRegistryValueStore"/> 端口注入：默认生产适配器，单测用内存实现；
    /// 写失败转 <see cref="SettingsWriteException"/> 上浮，禁止吞异常伪报成功。
    /// </summary>
    public sealed class RegistryInsertPhotosSettingsStore : IInsertPhotosUserSettingsStore
    {
        private const string EmptySentinel = "__EMPTY__";

        private const string KeyHeight = "LastImageHeightCM";
        private const string KeyFolder = "LastFolderPath";
        private const string KeyNeedDescription = "NeedDescription";
        private const string KeyUseFilename = "UseFilenameAsDescription";
        private const string KeyUseFolderName = "UseFolderNameAsDescription";
        private const string KeyRemovePrefix = "RemoveFilenameNumberPrefix";
        private const string KeyIncludeRoot = "IncludeRootImages";
        private const string KeyIncludeSub = "IncludeSubFolderImages";
        private const string KeyAutoNumbering = "AutoNumbering";
        private const string KeyUseNative = "UseNativeNumbering";
        private const string KeyAlignment = "NumberAlignment";
        private const string KeyPosition = "NumberPosition";

        private readonly IRegistryValueStore _values;

        public RegistryInsertPhotosSettingsStore()
            : this(new CurrentUserRegistryValueStore())
        {
        }

        public RegistryInsertPhotosSettingsStore(IRegistryValueStore values)
        {
            _values = values ?? throw new ArgumentNullException(nameof(values));
        }

        public InsertPhotosUserSettings Load()
        {
            return new InsertPhotosUserSettings
            {
                LastImageHeightCm = MapEmpty(ReadRaw(KeyHeight, "")),
                LastFolderPath = ReadRaw(KeyFolder, ""),
                NeedDescription = ReadRaw(KeyNeedDescription, "") == "True",
                UseFilenameAsDescription = ReadRaw(KeyUseFilename, "") == "True",
                UseFolderNameAsDescription = ReadRaw(KeyUseFolderName, "") == "True",
                RemoveFilenameNumberPrefix = ReadRaw(KeyRemovePrefix, "") == "True",
                IncludeRootImages = ReadBoolDefaultTrue(KeyIncludeRoot),
                IncludeSubFolderImages = ReadBoolDefaultTrue(KeyIncludeSub),
                FolderMaxDepth = ParseFolderDepth(ReadRaw("FolderMaxDepth", "1")),
                FolderTitleFormat = ParseFolderTitleFormat(ReadRaw("FolderTitleFormat", "0")),
                AutoNumbering = ReadRaw(KeyAutoNumbering, "") == "True",
                UseNativeNumbering = ReadRaw(KeyUseNative, "") == "True",
                NumberAlignment = ParseAlignment(ReadRaw(KeyAlignment, "2")),
                NumberPosition = ParsePosition(ReadRaw(KeyPosition, "1")),
            };
        }

        public void Save(InsertPhotosUserSettings value)
        {
            if (value == null) throw new ArgumentNullException(nameof(value));
            Write(KeyHeight, string.IsNullOrEmpty(value.LastImageHeightCm) ? EmptySentinel : value.LastImageHeightCm);
            Write(KeyFolder, value.LastFolderPath ?? "");
            Write(KeyNeedDescription, value.NeedDescription ? "True" : "False");
            Write(KeyUseFilename, value.UseFilenameAsDescription ? "True" : "False");
            Write(KeyUseFolderName, value.UseFolderNameAsDescription ? "True" : "False");
            Write(KeyRemovePrefix, value.RemoveFilenameNumberPrefix ? "True" : "False");
            Write(KeyIncludeRoot, value.IncludeRootImages ? "True" : "False");
            Write(KeyIncludeSub, value.IncludeSubFolderImages ? "True" : "False");
            Write("FolderMaxDepth", value.FolderMaxDepth.ToString());
            Write("FolderTitleFormat", ((int)value.FolderTitleFormat).ToString());
            Write(KeyAutoNumbering, value.AutoNumbering ? "True" : "False");
            Write(KeyUseNative, value.UseNativeNumbering ? "True" : "False");
            Write(KeyAlignment, value.NumberAlignment.ToString());
            Write(KeyPosition, value.NumberPosition.ToString());
        }

        private static string MapEmpty(string raw) => raw == EmptySentinel ? "" : raw;

        internal static int ParseFolderDepth(string raw)
            => int.TryParse(raw, out int value) && value >= 0 && value <= 3 ? value : 1;

        internal static FolderTitleFormat ParseFolderTitleFormat(string raw)
            => raw == "1" ? FolderTitleFormat.RelativePath : FolderTitleFormat.CurrentFolderName;

        private bool ReadBoolDefaultTrue(string key)
        {
            string value = ReadRaw(key, "");
            return string.IsNullOrEmpty(value) || value == "True";
        }

        private static int ParseAlignment(string raw)
        {
            return int.TryParse(raw, out int result) && result == 1 ? 1 : 2;
        }

        private static int ParsePosition(string raw)
        {
            return int.TryParse(raw, out int result) && result == 2 ? 2 : 1;
        }

        private string ReadRaw(string keyName, string defaultValue)
        {
            var raw = _values.Read(keyName, defaultValue);
            return raw != null ? raw.ToString() : defaultValue;
        }

        private void Write(string keyName, string value)
        {
            try
            {
                _values.Write(keyName, value, RegistryValueKind.String);
            }
            catch (Exception ex)
            {
                throw new SettingsWriteException("user", keyName, ex);
            }
        }
    }
}
