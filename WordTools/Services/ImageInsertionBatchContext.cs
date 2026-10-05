using System;
using System.Collections.Generic;
using WordTools.Services.Tables;

namespace WordTools.Services
{
    public sealed class FloatingShapeAnchor
    {
        public FloatingShapeAnchor(int start, int end)
        {
            Start = start;
            End = end;
        }

        public int Start { get; }

        public int End { get; }
    }

    public sealed class FloatingShapeIndex
    {
        private readonly FloatingShapeAnchor[] _anchors;

        private FloatingShapeIndex(FloatingShapeAnchor[] anchors)
        {
            _anchors = anchors ?? new FloatingShapeAnchor[0];
        }

        public static FloatingShapeIndex Create(IEnumerable<FloatingShapeAnchor> anchors)
        {
            var list = anchors != null
                ? new List<FloatingShapeAnchor>(anchors)
                : new List<FloatingShapeAnchor>();

            list.Sort((left, right) => left.Start.CompareTo(right.Start));
            return new FloatingShapeIndex(list.ToArray());
        }

        public bool HasShapeInRange(int rangeStart, int rangeEnd)
        {
            if (_anchors.Length == 0 || rangeEnd < rangeStart)
            {
                return false;
            }

            int index = FindFirstCandidateIndex(rangeStart);
            for (int i = index; i < _anchors.Length; i++)
            {
                FloatingShapeAnchor anchor = _anchors[i];
                if (anchor.Start > rangeEnd)
                {
                    break;
                }

                if (anchor.Start >= rangeStart && anchor.End <= rangeEnd)
                {
                    return true;
                }
            }

            return false;
        }

        private int FindFirstCandidateIndex(int rangeStart)
        {
            int low = 0;
            int high = _anchors.Length - 1;
            int result = _anchors.Length;

            while (low <= high)
            {
                int mid = low + ((high - low) / 2);
                if (_anchors[mid].Start >= rangeStart)
                {
                    result = mid;
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }

            return result;
        }
    }

    public sealed class ImageInsertionBatchContext
    {
        private readonly Dictionary<int, ImageRowAvailability> _rowAvailabilityCache = new Dictionary<int, ImageRowAvailability>();

        // N 列只读快照缓存。键包含行号与读取列数：同一行在不同 ImagesPerRow 下是不同快照，
        // 只按行号缓存会把「按 2 列读到的行」错误复用给 4 列布局。
        private readonly Dictionary<long, TableRowSnapshot> _rowSnapshotCache = new Dictionary<long, TableRowSnapshot>();

        private FloatingShapeIndex _floatingShapeIndex;

        public ImageInsertionBatchContext(InsertionPerformanceDiagnostics diagnostics = null)
        {
            Diagnostics = diagnostics ?? new InsertionPerformanceDiagnostics();
        }

        public InsertionPerformanceDiagnostics Diagnostics { get; }

        /// <summary>Operation-owned write marker; invoked only after required reads, immediately before a Word mutation.</summary>
        internal Action BeforeMutation { get; set; }

        public bool TryGetCachedRowAvailability(int rowIndex, out ImageRowAvailability rowAvailability)
        {
            return _rowAvailabilityCache.TryGetValue(rowIndex, out rowAvailability);
        }

        public void CacheRowAvailability(ImageRowAvailability rowAvailability)
        {
            if (rowAvailability == null)
            {
                return;
            }

            _rowAvailabilityCache[rowAvailability.RowIndex] = rowAvailability;
        }

        public void ClearRowAvailability()
        {
            _rowAvailabilityCache.Clear();
            _rowSnapshotCache.Clear();
        }

        /// <summary>
        /// 读取 N 列只读快照缓存。
        /// </summary>
        internal bool TryGetCachedRowSnapshot(int rowIndex, int columnCount, out TableRowSnapshot snapshot)
        {
            return _rowSnapshotCache.TryGetValue(BuildSnapshotKey(rowIndex, columnCount), out snapshot);
        }

        internal void CacheRowSnapshot(TableRowSnapshot snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            _rowSnapshotCache[BuildSnapshotKey(snapshot.RowIndex, snapshot.ColumnCount)] = snapshot;
        }

        /// <summary>
        /// 按行失效：结构写入、图片写入、描述写入和编号写入后，该行的列状态可能已改变。
        /// </summary>
        internal void InvalidateRowSnapshot(int rowIndex)
        {
            var staleKeys = new List<long>();
            foreach (var entry in _rowSnapshotCache)
            {
                if (RowIndexOfKey(entry.Key) == rowIndex)
                {
                    staleKeys.Add(entry.Key);
                }
            }

            for (int i = 0; i < staleKeys.Count; i++)
            {
                _rowSnapshotCache.Remove(staleKeys[i]);
            }
        }

        private static long BuildSnapshotKey(int rowIndex, int columnCount)
        {
            return ((long)rowIndex << 32) | (uint)columnCount;
        }

        private static int RowIndexOfKey(long key)
        {
            return (int)(key >> 32);
        }

        public FloatingShapeIndex GetOrCreateFloatingShapeIndex(Func<FloatingShapeIndex> factory)
        {
            if (_floatingShapeIndex == null)
            {
                _floatingShapeIndex = factory != null
                    ? factory()
                    : FloatingShapeIndex.Create(null);
            }

            return _floatingShapeIndex;
        }

        public void InvalidateFloatingShapeIndex()
        {
            _floatingShapeIndex = null;
        }
    }
}
