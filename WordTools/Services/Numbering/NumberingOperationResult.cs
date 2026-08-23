using System.Collections.Generic;

namespace WordTools.Services.Numbering
{
    internal sealed class NumberingOperationResult
    {
        public int Attempted { get; private set; }
        public int Succeeded { get; private set; }
        public List<string> Failures { get; } = new List<string>();

        public bool IsSuccess => Attempted > 0 && Failures.Count == 0;
        public bool IsNoOp => Attempted == 0 && Failures.Count == 0;
        public bool IsPartial => Succeeded > 0 && Failures.Count > 0;

        public void RecordSuccess()
        {
            Attempted++;
            Succeeded++;
        }

        public void RecordFailure(string message)
        {
            Attempted++;
            Failures.Add(message ?? "未知编号错误");
        }

        public void Merge(NumberingOperationResult other)
        {
            if (other == null)
            {
                return;
            }

            Attempted += other.Attempted;
            Succeeded += other.Succeeded;
            Failures.AddRange(other.Failures);
        }
    }
}
