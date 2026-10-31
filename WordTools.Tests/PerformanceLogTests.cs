using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class PerformanceLogTests
    {
        [Fact]
        public void Supplemental_measurements_preserve_the_legacy_header_and_include_residual()
        {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".csv");
            string detail = Path.ChangeExtension(path, "performance.csv");
            try
            {
                var diagnostics = new InsertionPerformanceDiagnostics();
                diagnostics.RecordTicks("execution.total", Stopwatch.Frequency);
                diagnostics.RecordTicks("phase.images", Stopwatch.Frequency / 2);
                diagnostics.RecordTicks("sample.images.1-50", Stopwatch.Frequency / 2);
                var entry = new BenchmarkLogEntry { Status = "Completed", Diagnostics = diagnostics };
                BenchmarkLogService.AppendCsv(path, entry);
                BenchmarkLogService.AppendCsv(path, entry);
                string[] legacy = File.ReadAllLines(path, Encoding.UTF8);
                Assert.Equal(legacy[0].Split(',').Length, legacy[1].Split(',').Length);
                string[] lines = File.ReadAllLines(detail, Encoding.UTF8);
                Assert.Equal("schema_version,timestamp_utc,status,metric,count,total_ticks,frequency,total_ms", lines[0]);
                Assert.Single(Array.FindAll(lines, line => line.StartsWith("schema_version,")));
                Assert.Contains(lines, line => line.Contains(",execution.unattributed,") && line.EndsWith(",500.000000"));
                Assert.Contains(lines, line => line.Contains(",sample.images.1-50,"));
            }
            finally
            {
                if (File.Exists(path)) File.Delete(path);
                if (File.Exists(detail)) File.Delete(detail);
            }
        }
    }
}
