using System.Collections.Generic;

namespace WordTools.Services
{
    internal sealed class BatchInsertRequest
    {
        public IReadOnlyList<BatchInsertGroup> Groups { get; set; }
        public float MinHeight { get; set; }
        public bool NeedDescription { get; set; }
        public bool UseFileNameAsDescription { get; set; }
        public bool RemoveFilenameNumberPrefix { get; set; }
        public bool UseFolderNameAsDescription { get; set; }
        public bool NeedAutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }
        public int NumberAlignment { get; set; }
        public int NumberPosition { get; set; }
    }
}
