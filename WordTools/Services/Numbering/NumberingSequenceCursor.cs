using System;

namespace WordTools.Services.Numbering
{
    internal sealed class NumberingSequenceCursor
    {
        private int _next;

        public NumberingSequenceCursor(int start)
        {
            if (start <= 0)
            {
                throw new ArgumentOutOfRangeException(nameof(start));
            }

            _next = start;
        }

        public int TakeNext()
        {
            int current = _next;
            _next++;
            return current;
        }
    }
}
