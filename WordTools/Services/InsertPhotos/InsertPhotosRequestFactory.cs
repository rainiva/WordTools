using System;
using System.Diagnostics;
using WordTools.Services.Numbering;

namespace WordTools.Services
{
    /// <summary>
    /// 插图请求的唯一构造点：三入口（插入文件夹、选择文件、自动化预设）
    /// 都只产出 <see cref="InsertPhotosInput"/>，由本工厂映射为 <see cref="InsertPhotosRequest"/>。
    /// 工厂不发明规则：编号归一与越界拒绝全部委托 <see cref="NumberingOptionsPolicy"/>，
    /// 每行图片数等范围校验仍由下游 <c>BatchInsertOptions.Create</c> 把关（工厂不静默钳位）。
    /// </summary>
    internal sealed class InsertPhotosRequestFactory
    {
        internal InsertPhotosRequest Create(InsertPhotosInput input)
        {
            if (input == null)
            {
                throw new ArgumentNullException(nameof(input));
            }

            var numbering = NumberingOptionsPolicy.Normalize(
                input.UseNativeNumbering, input.NumberAlignment, input.NumberPosition);
            if (numbering.WasNormalized)
            {
                WordToolsLog.Warn(
                    "[InsertPhotosRequest] 原生编号不支持编号在描述后，已归一为在描述前。");
            }

            // 目录选项只在文件夹入口生效；选文件请求不能被未使用的目录设置阻塞。
            var folderOptions = input.Mode == InsertPhotosRequestMode.Folder
                ? new FolderInsertOptions(input.FolderMaxDepth, input.FolderTitleFormat)
                : new FolderInsertOptions();
            return new InsertPhotosRequest(input, numbering.NumberAlignment, numbering.NumberPosition, folderOptions);
        }
    }
}
