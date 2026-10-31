namespace WordTools.Services
{
    internal sealed class BatchInsertGroup
    {
        public string Title { get; set; }
        // 显示标题可含相对路径；图片说明仍使用原始末级文件夹名称。
        public string FolderName { get; set; }
        public string[] Files { get; set; }
        public bool CreateTitleRow { get; set; }
    }
}
