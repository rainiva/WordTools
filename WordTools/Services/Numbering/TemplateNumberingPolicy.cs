using System;

namespace WordTools.Services.Numbering
{
    internal enum PhotoNumberingCandidateState { Excluded, Eligible, Ambiguous }

    internal sealed class PhotoNumberingCandidate
    {
        internal PhotoNumberingCandidate(PhotoNumberingCandidateState state, int? number = null, string reason = null)
        {
            State = state;
            Number = number;
            Reason = reason;
        }
        internal PhotoNumberingCandidateState State { get; }
        internal int? Number { get; }
        internal string Reason { get; }
    }

    /// <summary>Finds the last trusted caption in document order; uncertain later content cannot be skipped.</summary>
    internal static class TemplateNumberingPolicy
    {
        internal static bool TryResolveStartNumber(int startRow, int columns,
            Func<int, int, PhotoNumberingCandidate> read, out int next, out string error)
        {
            next = 1;
            error = null;
            if (startRow < 1 || columns < 1 || read == null)
            {
                error = "无法确定编号扫描范围。";
                return false;
            }
            for (int row = startRow - 1; row >= 1; row--)
                for (int column = columns; column >= 1; column--)
                {
                    PhotoNumberingCandidate candidate;
                    try { candidate = read(row, column); }
                    catch (Exception ex)
                    {
                        error = string.Format("第 {0} 行第 {1} 列：读取照片编号失败：{2}", row, column, ex.Message);
                        return false;
                    }
                    if (!TryResolveCandidate(candidate, row, column, out next, out error)) return false;
                    if (candidate.State == PhotoNumberingCandidateState.Eligible) return true;
                }
            return true;
        }

        internal static bool TryResolveCandidate(PhotoNumberingCandidate candidate, int row, int column,
            out int next, out string error)
        {
            next = 1;
            error = null;
            if (candidate != null && candidate.State == PhotoNumberingCandidateState.Excluded) return true;
            if (candidate == null || candidate.State != PhotoNumberingCandidateState.Eligible
                || !candidate.Number.HasValue || candidate.Number.Value <= 0 || candidate.Number.Value == int.MaxValue)
            {
                error = string.Format("第 {0} 行第 {1} 列：照片编号来源不确定或数值无效。{2}", row, column, candidate?.Reason);
                return false;
            }
            next = candidate.Number.Value + 1;
            return true;
        }
    }
}
