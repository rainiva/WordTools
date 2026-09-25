using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace NumberingRefreshE2E
{
    /// <summary>
    /// V2 Task 6：编号刷新三路径（planner / regex 快路径 / InlineShapes 慢路径）等价性取证。
    ///
    /// 真实 Word 中三条路径由内容自动派发、互斥执行，无法在同一文档上并列运行；
    /// 本 runner 的取证方式（每个 AC-EQ-* 案例）：
    /// 1. planner 投影：反射调用 NumberingRefreshPipeline.TryCreateRefreshPlan（纯读、无副作用），
    ///    导出逐操作 Operations 序列；
    /// 2. 旧路径实跑：对同一内容（可通过不同光标位分别落入 regex 快路径 / 慢路径）反射调用
    ///    RefreshTableNumberingWithResult，逐格 before/after 快照差分推导实际效果；
    /// 3. 派发路径由 progress 文案标记识别（计划路径 / 快速路径 / 结构检查）。
    /// pytest 侧断言「planner 投影 == 实际效果」，已知不等价组合以 xfail(strict=True) 保留。
    ///
    /// 文档为 Documents.Add() 的内存副本，用完 Close(false) + Quit，不落盘、不注册。
    /// </summary>
    internal static class PathEquivalenceRunner
    {
        private static readonly Regex LeadingNumber = new Regex(@"^(\d+)\.");

        internal static int Run(Program.Options options, Dictionary<string, object> payload)
        {
            var fixtures = new Dictionary<string, Func<Fixture>>(StringComparer.OrdinalIgnoreCase)
            {
                ["AC-EQ-STRAY"] = BuildStrayRenumberFixture,
                ["AC-EQ-SLOW-MISSING"] = BuildSlowMissingFixture,
                ["AC-EQ-SEQ"] = BuildSeqFixture,
                ["AC-EQ-CURSOR-BASE"] = BuildCursorBaseFixture,
                ["AC-EQ-MERGED"] = BuildMergedFixture,
                ["AC-EQ-NATIVE"] = BuildNativeFixture,
            };

            Func<Fixture> factory;
            if (!fixtures.TryGetValue(options.CaseId, out factory))
            {
                payload["error"] = "unsupported equivalence case: " + options.CaseId;
                return 1;
            }

            var fixture = factory();
            payload["case_id"] = options.CaseId;
            payload["description"] = fixture.Description;

            Application word = null;
            try
            {
                var wordToolsPath = Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll");
                if (!File.Exists(wordToolsPath))
                {
                    payload["error"] = "missing WordTools.dll; build WordTools Release first";
                    return 1;
                }

                var imagePath = Path.Combine(options.RepoRoot, "automation", "assets", "images", "selected-4", "01.jpg");
                if (!File.Exists(imagePath))
                {
                    payload["error"] = "missing fixture image 01.jpg; run generate-fixtures";
                    return 1;
                }

                var wordToolsAssembly = Assembly.LoadFrom(wordToolsPath);
                var pipelineType = wordToolsAssembly.GetType("WordTools.Services.NumberingRefreshPipeline", throwOnError: true);
                var tryCreatePlan = pipelineType.GetMethod("TryCreateRefreshPlan", BindingFlags.NonPublic | BindingFlags.Static);
                var refresh = pipelineType.GetMethod("RefreshTableNumberingWithResult", BindingFlags.NonPublic | BindingFlags.Static);
                if (tryCreatePlan == null || refresh == null)
                {
                    payload["error"] = "pipeline reflection bind failed";
                    return 1;
                }

                word = new Application { Visible = options.Visible };
                word.DisplayAlerts = WdAlertLevel.wdAlertsNone;

                var variants = new List<object>();
                foreach (var cursorRow in fixture.CursorRows)
                {
                    variants.Add(RunVariant(word, wordToolsAssembly, tryCreatePlan, refresh, fixture, imagePath, cursorRow));
                }

                payload["variants"] = variants;
                payload["pass"] = true;
                return 0;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.GetType().Name + ": " + ex.Message;
                payload["error_stack"] = ex.ToString();
                return 1;
            }
            finally
            {
                if (word != null)
                {
                    try { word.Quit(false); } catch { }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
                }
            }
        }

        private static object RunVariant(
            Application word,
            Assembly assembly,
            MethodBase tryCreatePlan,
            MethodInfo refresh,
            Fixture fixture,
            string imagePath,
            int cursorRow)
        {
            Document doc = null;
            try
            {
                doc = word.Documents.Add();
                var table = doc.Tables.Add(doc.Range(0, 0), fixture.RowCount, fixture.ColumnCount);
                BuildCells(doc, table, fixture, imagePath);

                table.Cell(cursorRow, 1).Range.Select();

                // planner 投影（纯读，无副作用；与 pipeline 内部的计划输入完全同源）
                var plan = tryCreatePlan.Invoke(null, new object[] { table, fixture.RowCount, fixture.ColumnCount });
                var plannerDump = SerializePlan(plan);

                var before = CaptureTable(table);
                var progressMessages = new List<string>();
                Action<string> progress = message => progressMessages.Add(message ?? string.Empty);

                var result = refresh.Invoke(null, new object[] { table, doc, 2, progress });
                var after = CaptureTable(table);

                var variant = new Dictionary<string, object>
                {
                    ["cursor_row"] = cursorRow,
                    ["dispatch_path"] = DetectPath(progressMessages),
                    ["planner"] = plannerDump,
                    ["before"] = before,
                    ["after"] = after,
                    ["observed_effects"] = DiffEffects(before, after),
                    ["result"] = SerializeResult(result),
                    ["progress"] = progressMessages,
                };
                return variant;
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(false); } catch { }
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                }
            }
        }

        #region fixture 规格

        private sealed class Fixture
        {
            internal string CaseId;
            internal string Description;
            internal int RowCount;
            internal int ColumnCount;
            internal int[] CursorRows = new[] { 1 };
            internal readonly List<int[]> Images = new List<int[]>();          // {row,col}
            internal readonly List<int[]> NativeCells = new List<int[]>();    // {row,col,startAt}
            internal readonly List<string[]> Texts = new List<string[]>();    // {row,col,text}
            internal readonly List<int[]> SeqCells = new List<int[]>();       // {row,col}
            internal readonly List<int[]> Merges = new List<int[]>();         // {row,colFrom,colTo}
        }

        private static Fixture BuildStrayRenumberFixture()
        {
            // 孤立编号（无配对图片的编号格）：planner 拒绝认领 → regex 快路径把孤立编号
            // 当普通格子续排；planner 语义应为 Clear。
            var fixture = new Fixture
            {
                CaseId = "AC-EQ-STRAY",
                Description = "3列：图片在1/2列；描述行第3列无图却有编号7（孤立编号）",
                RowCount = 2,
                ColumnCount = 3,
            };
            fixture.Images.Add(new[] { 1, 1 });
            fixture.Images.Add(new[] { 1, 2 });
            fixture.Texts.Add(new[] { "2", "1", "1. alpha" });
            fixture.Texts.Add(new[] { "2", "2", "2. beta" });
            fixture.Texts.Add(new[] { "2", "3", "7. gamma" });
            return fixture;
        }

        private static Fixture BuildSlowMissingFixture()
        {
            // 缺号描述行 + 相邻孤立编号：planner 拒绝（孤立编号）；col1 无前导数字 →
            // regex 找不到编号行 → InlineShapes 慢路径为全部列补占位并重排（含无图片空列）。
            var fixture = new Fixture
            {
                CaseId = "AC-EQ-SLOW-MISSING",
                Description = "3列：图片仅第1列；描述行 col1 无编号文本、col2 孤立编号5、col3 空",
                RowCount = 2,
                ColumnCount = 3,
            };
            fixture.Images.Add(new[] { 1, 1 });
            fixture.Texts.Add(new[] { "2", "1", "alpha" });
            fixture.Texts.Add(new[] { "2", "2", "5. beta" });
            return fixture;
        }

        private static Fixture BuildSeqFixture()
        {
            // SEQ 域素材 + 孤立编号：实测 Word 构建里 { SEQ x \f "." } 直接报
            // 「错误!未定义书签」（PS COM 探针复现），普通 SEQ 结果只有 "1"（无点），
            // 而 ExtractSeqFieldNumber 要求 "N." → SEQ 编号对 planner 永远不可见。
            // 因此用 row4 col3 的文本孤立编号 "7." 迫使 planner 拒绝认领、落入旧路径，
            // 取证两条旧路径对 SEQ 格的实际处置（占位覆写 / 重排改写 vs planner 的 WriteText）。
            // 光标位 row1 → regex 快路径；row5 → InlineShapes 慢路径。
            var fixture = new Fixture
            {
                CaseId = "AC-EQ-SEQ",
                Description = "5行3列：图片(1,1)(1,2)(3,1)；row2 col2 为 SEQ 域格（planner 视为无编号）；row4 col3 文本孤立编号7",
                RowCount = 5,
                ColumnCount = 3,
                CursorRows = new[] { 1, 5 },
            };
            fixture.Images.Add(new[] { 1, 1 });
            fixture.Images.Add(new[] { 1, 2 });
            fixture.Images.Add(new[] { 3, 1 });
            fixture.Texts.Add(new[] { "2", "1", "1. alpha" });
            fixture.Texts.Add(new[] { "4", "1", "delta" });
            fixture.Texts.Add(new[] { "4", "3", "7. zeta" });
            fixture.SeqCells.Add(new[] { 2, 2 });
            return fixture;
        }

        private static Fixture BuildCursorBaseFixture()
        {
            // 从光标刷新：planner 全局连续计数（光标前格只计数不落笔）；regex 快路径的
            // baseNumber 只回看最后一列（此处恒为空 → 0），从 scanStart 起整段重排错位。
            var fixture = new Fixture
            {
                CaseId = "AC-EQ-CURSOR-BASE",
                Description = "3列4行两组图片；row4 col3 孤立编号9；光标停 row4（scanStart=3）",
                RowCount = 4,
                ColumnCount = 3,
                CursorRows = new[] { 4 },
            };
            fixture.Images.Add(new[] { 1, 1 });
            fixture.Images.Add(new[] { 1, 2 });
            fixture.Images.Add(new[] { 3, 1 });
            fixture.Images.Add(new[] { 3, 2 });
            fixture.Texts.Add(new[] { "2", "1", "1. alpha" });
            fixture.Texts.Add(new[] { "2", "2", "2. beta" });
            fixture.Texts.Add(new[] { "4", "1", "3. gamma" });
            fixture.Texts.Add(new[] { "4", "2", "8. delta" });
            fixture.Texts.Add(new[] { "4", "3", "9. stray" });
            return fixture;
        }

        private static Fixture BuildMergedFixture()
        {
            // 合并单元格/缺列：描述行 2/3 列合并 → Cell(2,3) 不可读。planner 认领并投影
            // Failure；计划路径执行时该格写入 COM 抛错 → RecordFailure。预期等价（GREEN 桩）。
            var fixture = new Fixture
            {
                CaseId = "AC-EQ-MERGED",
                Description = "3列：图片1/2/3列；描述行 col1=1. alpha，col2+col3 合并（col3 不可读）",
                RowCount = 2,
                ColumnCount = 3,
            };
            fixture.Images.Add(new[] { 1, 1 });
            fixture.Images.Add(new[] { 1, 2 });
            fixture.Images.Add(new[] { 1, 3 });
            fixture.Texts.Add(new[] { "2", "1", "1. alpha" });
            fixture.Texts.Add(new[] { "2", "2", "beta" });
            fixture.Merges.Add(new[] { 2, 2, 3 });
            return fixture;
        }

        private static Fixture BuildNativeFixture()
        {
            // 原生列表混排：planner 含任一生格即强制逐格写入；计划路径真实执行后
            // 期望最终编号与投影一致。预期等价（GREEN 桩）。
            var fixture = new Fixture
            {
                CaseId = "AC-EQ-NATIVE",
                Description = "2列：图片1/2列；描述行 col1 原生列表(StartAt=1)、col2 文本 2. beta",
                RowCount = 2,
                ColumnCount = 2,
            };
            fixture.Images.Add(new[] { 1, 1 });
            fixture.Images.Add(new[] { 1, 2 });
            fixture.Texts.Add(new[] { "2", "2", "2. beta" });
            fixture.NativeCells.Add(new[] { 2, 1, 1 });
            return fixture;
        }

        private static void BuildCells(Document doc, Table table, Fixture fixture, string imagePath)
        {
            foreach (var text in fixture.Texts)
            {
                var cell = table.Cell(int.Parse(text[0]), int.Parse(text[1]));
                var range = cell.Range;
                range.Text = text[2];
            }

            foreach (var image in fixture.Images)
            {
                var cell = table.Cell(image[0], image[1]);
                var range = cell.Range;
                range.Collapse(WdCollapseDirection.wdCollapseStart);
                var shape = doc.InlineShapes.AddPicture(imagePath, false, true, range);
                shape.Width = 40f;
            }

            foreach (var seq in fixture.SeqCells)
            {
                // 纯 SEQ 域（结果 "1"，无点）。实测：\f "." 开关在本机 Word 构建报
                // 「错误!未定义书签」（PS COM 探针复现），故不追加点；ExtractSeqFieldNumber
                // 因结果无点而取不到编号——这正是「SEQ 编号对 planner 不可见」的取证素材。
                var cell = table.Cell(seq[0], seq[1]);
                var cellRange = cell.Range;
                var fieldStart = cellRange.Start;
                cellRange.Text = " seq-native";
                var anchor = doc.Range(fieldStart, fieldStart);
                var field = anchor.Fields.Add(anchor, WdFieldType.wdFieldSequence, "EQSEQ", false);
                field.Update();
            }

            foreach (var native in fixture.NativeCells)
            {
                var cell = table.Cell(native[0], native[1]);
                cell.Range.Text = "alpha";

                object outlineNumbered = false;
                object name = "EQNativeList";
                var template = doc.ListTemplates.Add(ref outlineNumbered, ref name);
                var level = template.ListLevels[1];
                level.NumberFormat = "%1.";
                level.NumberStyle = WdListNumberStyle.wdListNumberStyleArabic;
                level.StartAt = native[2];
                level.TrailingCharacter = WdTrailingCharacter.wdTrailingSpace;

                // Text 赋值后原 Range 引用失效，必须重新取（COM 规则）。
                var bodyRange = cell.Range;
                bodyRange.SetRange(bodyRange.Start, bodyRange.End - 1);
                object continuePrevious = false;
                object applyTo = WdListApplyTo.wdListApplyToSelection;
                object defaultListBehavior = WdDefaultListBehavior.wdWord10ListBehavior;
                bodyRange.ListFormat.ApplyListTemplate(template, ref continuePrevious, ref applyTo, ref defaultListBehavior);
                bodyRange.ListFormat.ListLevelNumber = 1;
            }

            foreach (var merge in fixture.Merges)
            {
                var row = merge[0];
                var target = table.Cell(row, merge[2]);
                var source = table.Cell(row, merge[1]);
                source.Merge(target);
            }
        }

        #endregion

        #region 快照 / 序列化 / 反射

        private static List<object> CaptureTable(Table table)
        {
            var cells = new List<object>();
            int rowCount;
            int columnCount;
            try
            {
                rowCount = table.Rows.Count;
                columnCount = table.Columns.Count;
            }
            catch
            {
                return cells;
            }

            for (var row = 1; row <= rowCount; row++)
            {
                for (var col = 1; col <= columnCount; col++)
                {
                    var entry = new Dictionary<string, object>
                    {
                        ["row"] = row,
                        ["col"] = col,
                    };
                    try
                    {
                        var range = table.Cell(row, col).Range;
                        range.SetRange(range.Start, range.End - 1);
                        var text = (range.Text ?? string.Empty)
                            .Replace("\r", string.Empty)
                            .Replace("\n", string.Empty)
                            .Replace("\a", string.Empty)
                            .Trim();
                        entry["readable"] = true;
                        entry["text"] = text;
                        int parsed;
                        var match = LeadingNumber.Match(text);
                        entry["number"] = match != null
                            && match.Success
                            && int.TryParse(match.Groups[1].Value, out parsed)
                                ? (object)parsed
                                : null;
                        entry["images"] = range.InlineShapes.Count;
                        entry["native"] = range.ListFormat.ListType != WdListType.wdListNoNumbering;
                        try
                        {
                            entry["list_value"] = range.ListFormat.ListType != WdListType.wdListNoNumbering
                                ? (object)range.ListFormat.ListValue
                                : null;
                        }
                        catch
                        {
                            entry["list_value"] = null;
                        }
                        var seqCount = 0;
                        foreach (Field field in range.Fields)
                        {
                            try
                            {
                                if (field.Type == WdFieldType.wdFieldSequence)
                                {
                                    seqCount++;
                                }
                            }
                            catch
                            {
                            }
                        }

                        entry["seq_fields"] = seqCount;
                    }
                    catch (Exception ex)
                    {
                        entry["readable"] = false;
                        entry["error"] = ex.GetType().Name;
                        entry["number"] = null;
                        entry["native"] = false;
                        entry["list_value"] = null;
                        entry["seq_fields"] = 0;
                        entry["images"] = 0;
                        entry["text"] = null;
                    }

                    cells.Add(entry);
                }
            }

            return cells;
        }

        private static List<object> DiffEffects(List<object> before, List<object> after)
        {
            var effects = new List<object>();
            var afterByKey = new Dictionary<string, Dictionary<string, object>>();
            foreach (var entry in after)
            {
                var cell = (Dictionary<string, object>)entry;
                afterByKey[Key(cell["row"], cell["col"])] = cell;
            }

            foreach (var entry in before)
            {
                var cell = (Dictionary<string, object>)entry;
                Dictionary<string, object> later;
                if (!afterByKey.TryGetValue(Key(cell["row"], cell["col"]), out later))
                {
                    continue;
                }

                if (!Equals(cell["text"], later["text"])
                    || !Equals(cell["number"], later["number"])
                    || !Equals(cell["list_value"], later["list_value"])
                    || !Equals(cell["native"], later["native"])
                    || !Equals(cell["seq_fields"], later["seq_fields"])
                    || !Equals(cell["readable"], later["readable"]))
                {
                    effects.Add(new Dictionary<string, object>
                    {
                        ["row"] = cell["row"],
                        ["col"] = cell["col"],
                        ["before_text"] = cell["text"],
                        ["after_text"] = later["text"],
                        ["before_number"] = cell["number"],
                        ["after_number"] = later["number"],
                        ["before_list_value"] = cell["list_value"],
                        ["after_list_value"] = later["list_value"],
                        ["before_native"] = cell["native"],
                        ["after_native"] = later["native"],
                        ["before_seq_fields"] = cell["seq_fields"],
                        ["after_seq_fields"] = later["seq_fields"],
                    });
                }
            }

            return effects;
        }

        private static string Key(object row, object col)
        {
            return row + ":" + col;
        }

        private static Dictionary<string, object> SerializePlan(object plan)
        {
            var dump = new Dictionary<string, object>();
            if (plan == null)
            {
                dump["plan"] = null;
                return dump;
            }

            var type = plan.GetType();
            dump["has_image_rows"] = GetMember(plan, type, "HasImageRows");
            dump["has_stray_numbering"] = GetMember(plan, type, "HasStrayNumbering");
            dump["participating_cell_count"] = GetMember(plan, type, "ParticipatingCellCount");
            dump["pending_write_count"] = GetMember(plan, type, "PendingWriteCount");
            dump["has_native_numbering"] = GetMember(plan, type, "HasNativeNumbering");

            var operations = new List<object>();
            var sequence = GetMember(plan, type, "Operations") as IEnumerable;
            if (sequence != null)
            {
                foreach (var operation in sequence)
                {
                    var operationType = operation.GetType();
                    operations.Add(new Dictionary<string, object>
                    {
                        ["kind"] = Convert.ToString(GetMember(operation, operationType, "Kind")),
                        ["row"] = GetMember(operation, operationType, "RowIndex"),
                        ["col"] = GetMember(operation, operationType, "ColumnIndex"),
                        ["number"] = GetMember(operation, operationType, "Number"),
                        ["reason"] = GetMember(operation, operationType, "Reason"),
                    });
                }
            }

            dump["operations"] = operations;
            return dump;
        }

        private static Dictionary<string, object> SerializeResult(object result)
        {
            var type = result.GetType();
            var failures = new List<object>();
            var failureList = GetMember(result, type, "Failures") as IEnumerable;
            if (failureList != null)
            {
                foreach (var failure in failureList)
                {
                    failures.Add(Convert.ToString(failure));
                }
            }

            return new Dictionary<string, object>
            {
                ["attempted"] = GetMember(result, type, "Attempted"),
                ["succeeded"] = GetMember(result, type, "Succeeded"),
                ["failures"] = failures,
            };
        }

        private static object GetMember(object target, Type type, string name)
        {
            var property = type.GetProperty(name, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
            return property == null ? null : property.GetValue(target, null);
        }

        private static string DetectPath(List<string> messages)
        {
            var joined = string.Join("|", messages.ToArray());
            if (joined.IndexOf("计划路径", StringComparison.Ordinal) >= 0)
            {
                return "planner";
            }

            if (joined.IndexOf("快速路径", StringComparison.Ordinal) >= 0
                || joined.IndexOf("正在快速更新编号", StringComparison.Ordinal) >= 0)
            {
                return "regex";
            }

            if (joined.IndexOf("正在检查表格结构", StringComparison.Ordinal) >= 0
                || joined.IndexOf("扫描完成", StringComparison.Ordinal) >= 0
                || joined.IndexOf("正在重新编号", StringComparison.Ordinal) >= 0
                || joined.IndexOf("添加", StringComparison.Ordinal) >= 0)
            {
                return "slow";
            }

            return "unknown";
        }

        #endregion
    }
}
