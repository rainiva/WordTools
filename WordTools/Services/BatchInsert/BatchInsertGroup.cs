namespace WordTools.Services
{
    internal sealed class BatchInsertGroup
    {
        public string Title { get; set; }
        public string[] Files { get; set; }
        public bool CreateTitleRow { get; set; }
    }
}
