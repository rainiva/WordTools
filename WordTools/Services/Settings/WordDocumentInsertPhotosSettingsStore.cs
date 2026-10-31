using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 文档自定义属性唯一写入者（INV-WRITER）。COM 异常转换为可诊断的降级读取，不静默伪装成功。
    /// 图片高度 <c>__EMPTY__</c> 读取时映射为空串但保持“存在”语义（阻止回退），写入时空串编码为哨兵。
    /// </summary>
    public sealed class WordDocumentInsertPhotosSettingsStore : IInsertPhotosDocumentSettingsStore
    {
        private const string EmptySentinel = "__EMPTY__";
        private const int MsoPropertyTypeString = 4;

        private const string PropHeight = "LastImageHeightCM";
        private const string PropFolder = "LastFolderPath";
        private const string PropNeedDescription = "NeedDescription";
        private const string PropUseFilename = "UseFilenameAsDescription";
        private const string PropUseFolderName = "UseFolderNameAsDescription";
        private const string PropRemovePrefix = "RemoveFilenameNumberPrefix";
        private const string PropIncludeRoot = "IncludeRootImages";
        private const string PropIncludeSub = "IncludeSubFolderImages";

        public InsertPhotosDocumentSettings Load(object documentObj)
        {
            var record = new InsertPhotosDocumentSettings();
            var document = documentObj as Document;
            if (document == null) return record;

            record.LastImageHeightCm = ReadStringOrNull(document, PropHeight);
            if (record.LastImageHeightCm == EmptySentinel) record.LastImageHeightCm = "";
            record.LastFolderPath = ReadStringOrNull(document, PropFolder);
            record.NeedDescription = ReadBoolOrNull(document, PropNeedDescription);
            record.UseFilenameAsDescription = ReadBoolOrNull(document, PropUseFilename);
            record.UseFolderNameAsDescription = ReadBoolOrNull(document, PropUseFolderName);
            record.RemoveFilenameNumberPrefix = ReadBoolOrNull(document, PropRemovePrefix);
            record.IncludeRootImages = ReadBoolOrNull(document, PropIncludeRoot);
            record.IncludeSubFolderImages = ReadBoolOrNull(document, PropIncludeSub);
            string depth = ReadStringOrNull(document, "FolderMaxDepth");
            string title = ReadStringOrNull(document, "FolderTitleFormat");
            // Invalid document properties are absent overrides, allowing KeyDefault provenance.
            if (int.TryParse(depth, out int parsedDepth) && parsedDepth >= 0 && parsedDepth <= 3)
                record.FolderMaxDepth = parsedDepth;
            if (int.TryParse(title, out int parsedTitle) && parsedTitle >= 0 && parsedTitle <= 1)
                record.FolderTitleFormat = (WordTools.Services.FolderTitleFormat)parsedTitle;
            return record;
        }

        public void Save(object documentObj, InsertPhotosDocumentSettings value)
        {
            var document = documentObj as Document;
            if (document == null)
                throw new SettingsWriteException("document", nameof(documentObj),
                    new ArgumentException("期望 Word Document 对象，非 Document 输入拒绝空保存伪成功。", nameof(documentObj)));
            if (value == null) return;

            try
            {
                // Word permits in-memory property edits on readonly documents; they cannot persist to that file.
                if (document.ReadOnly)
                    throw new InvalidOperationException("当前 Word 文档为只读，无法保存文档插图设置。");
            }
            catch (Exception ex)
            {
                throw new SettingsWriteException("document", nameof(Document.ReadOnly), ex);
            }

            WriteString(document, PropHeight, string.IsNullOrEmpty(value.LastImageHeightCm) ? EmptySentinel : value.LastImageHeightCm);
            if (value.LastFolderPath != null) WriteString(document, PropFolder, value.LastFolderPath);
            WriteBool(document, PropNeedDescription, value.NeedDescription);
            WriteBool(document, PropUseFilename, value.UseFilenameAsDescription);
            WriteBool(document, PropUseFolderName, value.UseFolderNameAsDescription);
            WriteBool(document, PropRemovePrefix, value.RemoveFilenameNumberPrefix);
            WriteBool(document, PropIncludeRoot, value.IncludeRootImages);
            WriteBool(document, PropIncludeSub, value.IncludeSubFolderImages);
            if (value.FolderMaxDepth.HasValue) WriteString(document, "FolderMaxDepth", value.FolderMaxDepth.Value.ToString());
            if (value.FolderTitleFormat.HasValue) WriteString(document, "FolderTitleFormat", ((int)value.FolderTitleFormat.Value).ToString());
        }

        private static string ReadStringOrNull(Document doc, string name)
        {
            try
            {
                dynamic properties = doc.CustomDocumentProperties;
                int count = properties.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic prop = properties.Item(i);
                    if (prop.Name?.ToString() == name)
                        return prop.Value != null ? prop.Value.ToString() : "";
                }
                return null;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"[WordDocumentInsertPhotosSettingsStore] Read {name} error: {ex.Message}");
                return null;
            }
        }

        private static bool? ReadBoolOrNull(Document doc, string name)
        {
            string raw = ReadStringOrNull(doc, name);
            if (raw == null) return null;
            return raw == "True";
        }

        private static void WriteString(Document doc, string name, string value)
        {
            try
            {
                dynamic properties = doc.CustomDocumentProperties;
                bool found = false;
                int count = properties.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic prop = properties.Item(i);
                    if (prop.Name?.ToString() == name)
                    {
                        prop.Value = value;
                        found = true;
                        break;
                    }
                }
                if (!found)
                    properties.Add(name, false, MsoPropertyTypeString, value);
            }
            catch (Exception ex)
            {
                // 写失败结构化上浮：禁止只写 Debug 让 SaveEffective 递增伪成功计数。
                throw new SettingsWriteException("document", name, ex);
            }
        }

        private static void WriteBool(Document doc, string name, bool? value)
        {
            if (value.HasValue) WriteString(doc, name, value.Value ? "True" : "False");
        }
    }
}
