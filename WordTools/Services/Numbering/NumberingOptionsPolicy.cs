using System;

namespace WordTools.Services.Numbering
{
    /// <summary>编号选项校验/归一后的结果。<see cref="WasNormalized"/> 表示 native+「编号在描述后」被降为「在前」。</summary>
    public sealed class NumberingOptionsResult
    {
        internal NumberingOptionsResult(int numberAlignment, int numberPosition, bool wasNormalized)
        {
            NumberAlignment = numberAlignment;
            NumberPosition = numberPosition;
            WasNormalized = wasNormalized;
        }

        public int NumberAlignment { get; }

        public int NumberPosition { get; }

        public bool WasNormalized { get; }
    }

    /// <summary>
    /// 编号选项有效性的唯一决策点（INV-OWNER）：统一持有 alignment/position 范围校验，
    /// 以及「原生编号不支持编号在描述后」的归一规则。UI 状态、<c>BatchInsertOptions.Create</c>
    /// 与自动化入口都必经此处，杜绝各处各自维护数值规则导致的矛盾（取代旧的原生编号独立策略）。
    /// </summary>
    public static class NumberingOptionsPolicy
    {
        public const int PositionBefore = 1;
        public const int PositionAfter = 2;

        public static NumberingOptionsResult Normalize(
            bool useNativeNumbering, int numberAlignment, int numberPosition)
        {
            if (numberAlignment < 1 || numberAlignment > 3)
            {
                throw new ArgumentOutOfRangeException(nameof(numberAlignment));
            }

            if (numberPosition < PositionBefore || numberPosition > PositionAfter)
            {
                throw new ArgumentOutOfRangeException(nameof(numberPosition));
            }

            if (useNativeNumbering && numberPosition == PositionAfter)
            {
                return new NumberingOptionsResult(numberAlignment, PositionBefore, wasNormalized: true);
            }

            return new NumberingOptionsResult(numberAlignment, numberPosition, wasNormalized: false);
        }
    }
}
