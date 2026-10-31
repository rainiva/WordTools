using System;
using System.Diagnostics;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class InsertionPerformanceDiagnosticsTests
    {
        private static void Record(InsertionPerformanceDiagnostics diagnostics, string name, long ticks)
            => diagnostics.RecordTicks(name, ticks);

        private static long Ticks(InsertionPerformanceDiagnostics diagnostics, string name)
            => diagnostics.GetTicks(name);

        [Fact]
        public void Submillisecond_measurements_accumulate_before_conversion()
        {
            var diagnostics = new InsertionPerformanceDiagnostics();
            long quarterMillisecond = Stopwatch.Frequency / 4000;
            for (int i = 0; i < 8; i++) Record(diagnostics, "detail.add_picture", quarterMillisecond);
            Assert.Equal(quarterMillisecond * 8, Ticks(diagnostics, "detail.add_picture"));
            Assert.InRange(diagnostics.AddPictureMs, 1, 2);
            Assert.Equal(8, diagnostics.AddPictureCount);
        }

        [Fact]
        public void Negative_durations_do_not_reduce_an_accumulated_measurement()
        {
            var diagnostics = new InsertionPerformanceDiagnostics();
            Record(diagnostics, "phase.images", 100);
            Record(diagnostics, "phase.images", -100);
            Assert.Equal(100, Ticks(diagnostics, "phase.images"));
        }

        [Fact]
        public void Execution_residual_excludes_nested_detail_and_sample_measurements()
        {
            var diagnostics = new InsertionPerformanceDiagnostics();
            Record(diagnostics, "execution.total", Stopwatch.Frequency);
            Record(diagnostics, "phase.structure", Stopwatch.Frequency / 4);
            Record(diagnostics, "phase.images", Stopwatch.Frequency / 2);
            Record(diagnostics, "detail.add_picture", Stopwatch.Frequency / 3);
            Record(diagnostics, "sample.images.1-50", Stopwatch.Frequency / 2);
            Assert.Equal(Stopwatch.Frequency / 4, Ticks(diagnostics, "execution.unattributed"));
        }

        [Fact]
        public void Measurement_disposal_is_idempotent_and_records_exception_paths()
        {
            var diagnostics = new InsertionPerformanceDiagnostics();
            var measurement = diagnostics.Measure("phase.structure");
            try { using (measurement) throw new InvalidOperationException(); }
            catch (InvalidOperationException) { }
            long first = Ticks(diagnostics, "phase.structure");
            measurement.Dispose();
            Assert.Equal(first, Ticks(diagnostics, "phase.structure"));
            Assert.Equal(1, diagnostics.GetCount("phase.structure"));
        }
    }
}
