using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;

namespace WordTools.Services
{
    public sealed class InsertionPerformanceDiagnostics
    {
        // Phase measurements partition execution; detail and sample measurements are nested observations.
        // Accumulate Stopwatch ticks before conversion so short COM calls are not rounded to zero individually.
        private readonly Dictionary<string, long> _ticks = new Dictionary<string, long>(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _counts = new Dictionary<string, int>(StringComparer.Ordinal);

        public long CellAvailabilityMs => Milliseconds("detail.cell_availability");
        public int CellAvailabilityCount => GetCount("detail.cell_availability");

        public long FloatingShapeLookupMs => Milliseconds("detail.floating_shapes");
        public int FloatingShapeLookupCount => GetCount("detail.floating_shapes");

        public long OverwriteClearMs => Milliseconds("detail.overwrite_clear");
        public int OverwriteClearCount => GetCount("detail.overwrite_clear");

        public long AddPictureMs => Milliseconds("detail.add_picture");
        public int AddPictureCount => GetCount("detail.add_picture");

        public long CellValidationMs => Milliseconds("detail.cell_validation");
        public int CellValidationCount => GetCount("detail.cell_validation");

        public long PictureSizingMs => Milliseconds("detail.picture_sizing");
        public int PictureSizingCount => GetCount("detail.picture_sizing");

        public long ProgressUiMs => Milliseconds("detail.progress_ui");
        public int ProgressUiCount => GetCount("detail.progress_ui");

        public long DescriptionWriteMs => Milliseconds("detail.description_write");
        public int DescriptionWriteCount => GetCount("detail.description_write");

        /// <summary>计划执行阶段实际新增的表格列数。</summary>
        public int ColumnAddCount { get; private set; }

        public void RecordCellAvailabilityCheck(long elapsedMs)
        {
            RecordMilliseconds("detail.cell_availability", elapsedMs);
        }

        public void RecordFloatingShapeLookup(long elapsedMs)
        {
            RecordMilliseconds("detail.floating_shapes", elapsedMs);
        }

        public void RecordOverwriteClear(long elapsedMs)
        {
            RecordMilliseconds("detail.overwrite_clear", elapsedMs);
        }

        public void RecordAddPicture(long elapsedMs)
        {
            RecordMilliseconds("detail.add_picture", elapsedMs);
        }

        public void RecordCellValidation(long elapsedMs)
        {
            RecordMilliseconds("detail.cell_validation", elapsedMs);
        }

        public void RecordPictureSizing(long elapsedMs)
        {
            RecordMilliseconds("detail.picture_sizing", elapsedMs);
        }

        public void RecordProgressUi(long elapsedMs)
        {
            RecordMilliseconds("detail.progress_ui", elapsedMs);
        }

        public void RecordDescriptionWrite(long elapsedMs)
        {
            RecordMilliseconds("detail.description_write", elapsedMs);
        }

        /// <summary>记录一次计划加列动作实际新增的列数。</summary>
        public void RecordColumnAdd(int addedColumns)
        {
            if (addedColumns <= 0)
            {
                return;
            }

            ColumnAddCount += addedColumns;
        }

        public string BuildDetailedLog()
        {
            var sb = new StringBuilder();
            sb.AppendLine(BuildLine("行可用性检查", CellAvailabilityMs, CellAvailabilityCount));
            sb.AppendLine(BuildLine("浮动图片探测", FloatingShapeLookupMs, FloatingShapeLookupCount));
            sb.AppendLine(BuildLine("覆盖清理", OverwriteClearMs, OverwriteClearCount));
            sb.AppendLine(BuildLine("AddPicture", AddPictureMs, AddPictureCount));
            sb.AppendLine(BuildLine("Cell validation", CellValidationMs, CellValidationCount));
            sb.AppendLine(BuildLine("Picture sizing", PictureSizingMs, PictureSizingCount));
            sb.AppendLine(BuildLine("Progress UI", ProgressUiMs, ProgressUiCount));
            sb.AppendLine(BuildLine("描述/编号写入", DescriptionWriteMs, DescriptionWriteCount));
            sb.Append(BuildLine("计划加列", 0, ColumnAddCount));
            if (GetCount("execution.total") > 0)
            {
                sb.AppendLine();
                sb.AppendLine();
                sb.AppendLine("执行阶段（可相加；上方细项包含在阶段内）:");
                foreach (var name in MetricNames().Where(name => name.StartsWith("phase.", StringComparison.Ordinal)))
                    sb.AppendLine(BuildPreciseLine(name));
                sb.AppendLine(BuildPreciseLine("execution.unattributed"));
                sb.Append(BuildPreciseLine("execution.total"));
            }
            return sb.ToString();
        }

        internal void RecordTicks(string name, long elapsedTicks)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("A measurement name is required.", nameof(name));
            _ticks[name] = GetTicks(name) + Math.Max(0, elapsedTicks);
            _counts[name] = GetCount(name) + 1;
        }

        internal long GetTicks(string name)
        {
            if (name == "execution.unattributed")
                return Math.Max(0, GetTicks("execution.total") - _ticks
                    .Where(pair => pair.Key.StartsWith("phase.", StringComparison.Ordinal)).Sum(pair => pair.Value));
            return _ticks.TryGetValue(name, out var value) ? value : 0;
        }

        internal int GetCount(string name) => _counts.TryGetValue(name, out var count) ? count : 0;
        internal IEnumerable<string> MetricNames() => _ticks.Keys.OrderBy(name => name, StringComparer.Ordinal);
        internal double PreciseMilliseconds(string name) => GetTicks(name) * 1000.0 / Stopwatch.Frequency;
        private long Milliseconds(string name) => (long)PreciseMilliseconds(name);
        private void RecordMilliseconds(string name, long value)
            => RecordTicks(name, (long)(Math.Max(0, value) * (double)Stopwatch.Frequency / 1000));

        internal IDisposable Measure(string name) => new Measurement(this, name);

        private string BuildPreciseLine(string name)
            => string.Format(CultureInfo.InvariantCulture, "{0}: {1:F3}ms ({2}次)", name, PreciseMilliseconds(name), GetCount(name));

        private sealed class Measurement : IDisposable
        {
            private InsertionPerformanceDiagnostics _owner;
            private readonly string _name;
            private readonly long _started = Stopwatch.GetTimestamp();
            internal Measurement(InsertionPerformanceDiagnostics owner, string name) { _owner = owner; _name = name; }
            public void Dispose()
            {
                if (_owner == null) return;
                _owner.RecordTicks(_name, Stopwatch.GetTimestamp() - _started);
                _owner = null;
            }
        }

        private static string BuildLine(string label, long totalMs, int count)
        {
            return string.Format("{0}: {1}ms ({2}次)", label, totalMs, count);
        }
    }
}
