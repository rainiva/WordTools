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
    /// V2 Task 6 建立、Task 7 收敛的编号刷新等价取证。
    ///
    /// Task 7 后生产侧只剩唯一计划路径（Reader → Planner → Executor），本 runner 的取证方式：
    /// 1. planner 投影：反射调用 WordNumberingSnapshotReader + NumberingRefreshPlanner
    ///    （纯读、无副作用），导出逐操作 Operations 序列；
    /// 2. 真实执行：反射调用 TableNumberingService.RefreshTableNumberingWithResult，
    ///    逐格 before/after 快照差分推导实际效果；
    /// 3. 派发路径由 progress 文案识别：唯一计划路径标志「从第 N 行开始检查编号...」，
    ///    出现旧路径文案即视为发散（回归哨兵）。
    ///
    /// 光标位仍逐变体取证（scanStart 过滤是执行侧语义）；pytest 断言
    /// 「投影 ∩ scanStart 过滤 == 实际效果」。
    /// Default mode:
    /// 文档为 Documents.Add() 的内存副本，用完 Close(false) + Quit，不落盘、不注册。
    /// WORDTOOLS_E2E_VERIFY_REOPEN=1 additionally saves/reopens temporary documents and deletes them.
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
                var readerType = wordToolsAssembly.GetType("WordTools.Services.Numbering.WordNumberingSnapshotReader", throwOnError: true);
                var readRows = readerType.GetMethod("ReadRows", BindingFlags.Public | BindingFlags.Instance);
                var plannerType = wordToolsAssembly.GetType("WordTools.Services.Numbering.NumberingRefreshPlanner", throwOnError: true);
                var createPlan = plannerType.GetMethod("CreatePlan", BindingFlags.NonPublic | BindingFlags.Static);
                // Task 7：唯一生产入口（旧 NumberingRefreshPipeline 已删除）。
                var facadeType = wordToolsAssembly.GetType("WordTools.Services.TableNumberingService", throwOnError: true);
                var refresh = facadeType.GetMethod(
                    "RefreshTableNumberingWithResult", BindingFlags.NonPublic | BindingFlags.Static);
                if (readRows == null || createPlan == null || refresh == null)
                {
                    payload["error"] = "refresh entry reflection bind failed";
                    return 1;
                }

                var snapshotReader = Activator.CreateInstance(readerType);

                word = new Application { Visible = options.Visible };
                word.DisplayAlerts = WdAlertLevel.wdAlertsNone;

                var variants = new List<object>();
                foreach (var cursorRow in fixture.CursorRows)
                {
                    variants.Add(RunVariant(
                        word, snapshotReader, readRows, createPlan, refresh, fixture, imagePath, cursorRow));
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
            object snapshotReader,
            MethodInfo readRows,
            MethodInfo createPlan,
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

                // planner 投影（纯读，无副作用；与唯一计划路径内部的计划输入完全同源）
                var snapshot = readRows.Invoke(snapshotReader, new object[] { table });
                // 快照结果的成员是 internal（跨程序集反射必须显式带 NonPublic）。
                var instanceFlags = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;
                var rowsField = snapshot.GetType().GetField("Rows", instanceFlags);
                var columnCountField = snapshot.GetType().GetField("ColumnCount", instanceFlags);
                if (rowsField == null || columnCountField == null)
                {
                    throw new InvalidOperationException("snapshot reader bind failed: NumberingSnapshotReadResult fields missing");
                }

                var plan = createPlan.Invoke(null, new object[]
                {
                    rowsField.GetValue(snapshot),
                    columnCountField.GetValue(snapshot),
                });
                var plannerDump = SerializePlan(plan);

                var before = CaptureTable(table);
                var progressMessages = new List<string>();
                Action<string> progress = message => progressMessages.Add(message ?? string.Empty);

                var result = refresh.Invoke(null, new object[] { table, doc, 2, progress });
                var after = CaptureTable(table);
                var reopened = Environment.GetEnvironmentVariable("WORDTOOLS_E2E_VERIFY_REOPEN") == "1"
                    ? VerifySavedReopened(word, ref doc, after)
                    : null;

                var variant = new Dictionary<string, object>
                {
                    ["cursor_row"] = cursorRow,
                    ["scan_start"] = Math.Max(1, cursorRow - 1),
                    ["dispatch_path"] = DetectPath(progressMessages),
                    ["planner"] = plannerDump,
                    ["before"] = before,
                    ["after"] = after,
                    ["observed_effects"] = DiffEffects(before, after),
                    ["result"] = SerializeResult(result),
                    ["progress"] = progressMessages,
                    ["saved_reopened"] = reopened,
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

        private static object VerifySavedReopened(Application word, ref Document doc, List<object> expected)
        {
            var path = Path.Combine(Path.GetTempPath(), "wordtools-numbering-acceptance-" + Guid.NewGuid().ToString("N") + ".docx");
            var imageCount = doc.InlineShapes.Count;
            Document reopened = null;
            try
            {
                doc.SaveAs2(path);
                doc.Close(false);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                doc = null;
                reopened = word.Documents.Open(path, ReadOnly: true);
                var actual = CaptureTable(reopened.Tables[1]);
                if (actual.Count != expected.Count || reopened.InlineShapes.Count != imageCount)
                {
                    throw new InvalidOperationException("Saved numbering document shape or cell count changed.");
                }

                for (var index = 0; index < expected.Count; index++)
                {
                    var before = (Dictionary<string, object>)expected[index];
                    var after = (Dictionary<string, object>)actual[index];
                    foreach (var key in new[] { "row", "col", "readable", "text", "number", "native", "list_value", "seq_fields", "images" })
                    {
                        if (!Equals(before[key], after[key]))
                        {
                            throw new InvalidOperationException("Saved numbering cell changed: " + before["row"] + "," + before["col"] + " / " + key);
                        }
                    }
                }

                return new Dictionary<string, object>
                {
                    ["pass"] = true,
                    ["cell_count"] = actual.Count,
                    ["inline_shape_count"] = imageCount,
                    ["readonly_reopened"] = true,
                };
            }
            finally
            {
                if (reopened != null)
                {
                    reopened.Close(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(reopened);
                }

                var resolvedPath = Path.GetFullPath(path);
                var tempRoot = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                if (!resolvedPath.StartsWith(tempRoot, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException("Unexpected numbering acceptance cleanup path.");
                }
                if (File.Exists(resolvedPath)) File.Delete(resolvedPath);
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
            // 孤立编号（无配对图片的编号格）：planner 投影 Clear；Task 6 取证旧 regex 快路径
            // 把它当普通格子续排（分歧已收编，本案例作为回归哨兵保留）。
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
            // 缺号描述行 + 相邻孤立编号：planner 投影 WriteText(2,1)+Clear(2,2)；Task 6 取证
            // InlineShapes 慢路径为全部列补占位并重排（含无图片空列），分歧已收编。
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
            // 因此用 row4 col3 的文本孤立编号 "7." 取证旧路径对 SEQ 格的实际处置
            // （占位覆写 / 重排改写 vs planner 的 WriteText），该分歧已在 Task 7 收编。
            // 光标位 row1/row5 → 唯一计划路径，验证 scanStart 过滤（row5 时仅行 4+ 操作生效）。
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
            // 从光标刷新：planner 全局连续计数 + 执行器 scanStart 过滤（光标前格只计数不落笔）；
            // Task 6 取证旧 regex 快路径 baseNumber 只回看最后一列、整段重排错位，已收编。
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
            // Failure；唯一计划路径执行时该格写入 COM 抛错 → RecordFailure。等价锁定。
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
            // Task 7 后 regex/slow 文案是回归哨兵：生产侧任何一处出现都说明第二语义路径复活。
            if (joined.IndexOf("快速路径", StringComparison.Ordinal) >= 0
                || joined.IndexOf("正在快速更新编号", StringComparison.Ordinal) >= 0)
            {
                return "regex";
            }

            if (joined.IndexOf("正在检查表格结构", StringComparison.Ordinal) >= 0
                || joined.IndexOf("扫描完成", StringComparison.Ordinal) >= 0
                || joined.IndexOf("正在重新编号", StringComparison.Ordinal) >= 0)
            {
                return "slow";
            }

            if (joined.IndexOf("从第", StringComparison.Ordinal) >= 0
                || joined.IndexOf("计划路径", StringComparison.Ordinal) >= 0)
            {
                return "planner";
            }

            return "unknown";
        }

        #endregion
    }
}
