using System;
using System.IO;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// benchmark CSV 的 owned-row 恢复计数列契约（发布阻断修复 Task 7）。
    ///
    /// 两个新列 <c>inserted_owned_row_count</c> / <c>normalized_owned_row_count</c>
    /// 必须以固定顺序出现在 <c>skipped_clear_numbering</c> 之后、<c>error_message</c> 之前；
    /// 未设置时序列化为 0，正整数原样写出，回滚样本保留自己的计数（由状态列负责区分，
    /// 读取方据此把回滚/失败样本排除在性能中位数之外）。
    /// </summary>
    public sealed class BenchmarkLogServiceTests
    {
        private const string ExpectedHeader =
            "timestamp_utc,run_mode,status,document_path,log_path,source_path,total_files,processed_count,success_count,fail_count,merged_cell_count,cancelled,need_description,use_filename_as_description,use_foldername_as_description,auto_numbering,number_alignment,number_position,total_seconds,initialize_ms,clear_numbering_ms,calculate_start_number_ms,preallocate_rows_ms,insert_images_ms,wrap_up_ms,cell_availability_ms,cell_availability_count,floating_shape_lookup_ms,floating_shape_lookup_count,overwrite_clear_ms,overwrite_clear_count,add_picture_ms,add_picture_count,cell_validation_ms,cell_validation_count,picture_sizing_ms,picture_sizing_count,progress_ui_ms,progress_ui_count,description_write_ms,description_write_count,column_add_count,images_per_row,column_policy,skipped_clear_numbering,inserted_owned_row_count,normalized_owned_row_count,error_message";

        [Fact]
        public void AppendCsv_writes_the_owned_row_counter_columns_in_fixed_order()
        {
            string path = NewTempCsvPath();
            try
            {
                BenchmarkLogService.AppendCsv(path, new BenchmarkLogEntry { RunMode = "SelectedFiles", Status = "Completed" });

                string[] lines = File.ReadAllLines(path);
                Assert.Equal(ExpectedHeader, lines[0]);
            }
            finally
            {
                Cleanup(path);
            }
        }

        [Fact]
        public void Unset_counts_serialize_as_zero_not_empty()
        {
            string path = NewTempCsvPath();
            try
            {
                BenchmarkLogService.AppendCsv(path, new BenchmarkLogEntry { RunMode = "SelectedFiles", Status = "Completed" });

                string[] fields = DataFields(path);
                Assert.Equal("0", Field(fields, "inserted_owned_row_count"));
                Assert.Equal("0", Field(fields, "normalized_owned_row_count"));
            }
            finally
            {
                Cleanup(path);
            }
        }

        [Fact]
        public void Positive_counts_serialize_at_their_own_positions()
        {
            string path = NewTempCsvPath();
            try
            {
                BenchmarkLogService.AppendCsv(path, new BenchmarkLogEntry
                {
                    RunMode = "SelectedFiles",
                    Status = "Completed",
                    InsertedOwnedRowCount = 3,
                    NormalizedOwnedRowCount = 2,
                });

                string[] fields = DataFields(path);
                Assert.Equal("3", Field(fields, "inserted_owned_row_count"));
                Assert.Equal("2", Field(fields, "normalized_owned_row_count"));
            }
            finally
            {
                Cleanup(path);
            }
        }

        [Fact]
        public void Rolled_back_attempts_keep_their_counts()
        {
            string path = NewTempCsvPath();
            try
            {
                BenchmarkLogService.AppendCsv(path, new BenchmarkLogEntry
                {
                    RunMode = "SelectedFiles",
                    Status = "Rollbacked",
                    SuccessCount = 0,
                    InsertedOwnedRowCount = 3,
                    NormalizedOwnedRowCount = 3,
                });

                string[] fields = DataFields(path);
                Assert.Equal("Rollbacked", Field(fields, "status"));
                Assert.Equal("3", Field(fields, "inserted_owned_row_count"));
                Assert.Equal("3", Field(fields, "normalized_owned_row_count"));
            }
            finally
            {
                Cleanup(path);
            }
        }

        [Fact]
        public void Appended_rows_keep_the_header_field_count()
        {
            string path = NewTempCsvPath();
            try
            {
                BenchmarkLogService.AppendCsv(path, new BenchmarkLogEntry { RunMode = "SelectedFiles", Status = "Completed" });
                BenchmarkLogService.AppendCsv(path, new BenchmarkLogEntry
                {
                    RunMode = "SelectedFiles",
                    Status = "Completed",
                    InsertedOwnedRowCount = 1,
                });

                string[] lines = File.ReadAllLines(path);
                Assert.Equal(3, lines.Length);
                int headerFieldCount = lines[0].Split(',').Length;
                Assert.Equal(headerFieldCount, lines[1].Split(',').Length);
                Assert.Equal(headerFieldCount, lines[2].Split(',').Length);
            }
            finally
            {
                Cleanup(path);
            }
        }

        private static string Field(string[] fields, string column)
        {
            string[] header = ExpectedHeader.Split(',');
            int index = Array.IndexOf(header, column);
            Assert.True(index >= 0, "column missing from expected header: " + column);
            return fields[index];
        }

        private static string[] DataFields(string path)
        {
            string[] lines = File.ReadAllLines(path);
            Assert.True(lines.Length >= 2, "expected a data row in " + path);
            return lines[1].Split(',');
        }

        private static string NewTempCsvPath()
        {
            return Path.Combine(Path.GetTempPath(), "wordtools-benchmark-test-" + Guid.NewGuid().ToString("N") + ".csv");
        }

        private static void Cleanup(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (IOException)
            {
            }
        }
    }
}
