using System.Collections.Generic;
using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// 捕获失败详情供 headless E2E 断言，不弹窗。
    /// </summary>
    public sealed class CapturingFailureDetailsPresenter : IFailureDetailsPresenter
    {
        public List<(string fileName, string errorReason)> Failures { get; } =
            new List<(string fileName, string errorReason)>();

        public List<int> MergedCellRows { get; } = new List<int>();

        public List<string> OverwriteWarnings { get; } = new List<string>();

        public string LastSummary { get; private set; }

        public string[] FailureFileNames
        {
            get
            {
                var names = new string[Failures.Count];
                for (var i = 0; i < Failures.Count; i++)
                {
                    names[i] = Failures[i].fileName;
                }

                return names;
            }
        }

        public bool ShowDetails(
            string summary,
            List<(string fileName, string errorReason)> failures,
            List<int> mergedCellRows,
            List<string> overwriteWarnings)
        {
            Capture(failures, mergedCellRows, overwriteWarnings);
            LastSummary = summary;
            return false;
        }

        public void Capture(
            List<(string fileName, string errorReason)> failures,
            List<int> mergedCellRows,
            List<string> overwriteWarnings)
        {
            Failures.Clear();
            if (failures != null)
            {
                Failures.AddRange(failures);
            }

            MergedCellRows.Clear();
            if (mergedCellRows != null)
            {
                MergedCellRows.AddRange(mergedCellRows);
            }

            OverwriteWarnings.Clear();
            if (overwriteWarnings != null)
            {
                OverwriteWarnings.AddRange(overwriteWarnings);
            }
        }
    }
}
