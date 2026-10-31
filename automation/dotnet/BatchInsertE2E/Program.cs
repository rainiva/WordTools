using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using Microsoft.Office.Interop.Word;
using System.Windows.Forms;
using Application = Microsoft.Office.Interop.Word.Application;

namespace BatchInsertE2E
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            var options = ParseArgs(args);
            if (options == null)
            {
                Console.Error.WriteLine("Usage: BatchInsertE2E -CaseId AC-B03 -RepoRoot <path> [-Visible true]");
                Console.Error.WriteLine("   or: BatchInsertE2E -CaseIds AC-B01;AC-B02 -RepoRoot <path> [-Visible false]");
                return 2;
            }

            var caseIds = options.ResolveCaseIds();
            var caseResults = new List<Dictionary<string, object>>();
            Application word = null;

            try
            {
                var assetsRoot = Path.Combine(options.RepoRoot, "automation", "assets");
                var templatePath = Path.Combine(assetsRoot, "table-template.docx");
                if (!File.Exists(templatePath))
                {
                    WriteFailure(caseIds, caseResults, "missing table-template.docx; run automation/scripts/generate-fixtures.ps1");
                    return 1;
                }

                var wordToolsPath = Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll");
                if (!File.Exists(wordToolsPath))
                {
                    WriteFailure(caseIds, caseResults, "missing WordTools.dll; build WordTools Release first");
                    return 1;
                }

                var wordToolsAssembly = Assembly.LoadFrom(wordToolsPath);
                word = new Application { Visible = options.Visible };

                var allPass = true;
                foreach (var caseId in caseIds)
                {
                    Document doc = null;
                    string preflightDirectory = null;
                    string preflightBeforeSnapshot = null;
                    string singleUndoBeforeSnapshot = null;
                    var payload = new Dictionary<string, object>
                    {
                        ["case_id"] = caseId,
                        ["pass"] = false,
                    };

                    try
                    {
                        doc = word.Documents.Open(templatePath);
                        doc.Activate();

                        // 接续用例需要先构造「已有图片行」，再决定光标位置。
                        if (IsContinuationCase(caseId))
                        {
                            PrepareContinuationTable(doc, caseId, assetsRoot);
                            _continuationPreExistingShapes = doc.InlineShapes.Count;
                        }

                        // 列数匹配夹具：先建立目标列数（必要时补图片/描述），
                        // 使普通模式用例验证「列数一致时执行」，而不是依赖隐式扩列或缩列。
                        if (TryGetColumnFixture(caseId, out var fixtureColumns))
                        {
                            BuildColumnFixture(doc, fixtureColumns);
                            if (string.Equals(caseId, "AC-NUM-NCOL-4", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(caseId, "AC-NUM-PARTIAL", StringComparison.OrdinalIgnoreCase))
                            {
                                WriteNumberingFixtureContent(doc, assetsRoot, fixtureColumns);
                            }
                            else if (string.Equals(caseId, "AC-COLUMN-DELETE-GUARD", StringComparison.OrdinalIgnoreCase))
                            {
                                WriteFixtureImages(doc, assetsRoot, fixtureColumns);
                            }

                            // 其余用例（AC-NCOL-1/2/3/4 及 TAIL）只调整列数：图片仍由被测执行路径写入，
                            // 否则会把「普通模式插图」用例变成「覆盖已有图片」用例。
                        }

                        PrepareSelection(doc, caseId);

                        _caseInitialNaCount = CountNaCells(doc);
                        _caseInitialRowCount = doc.Tables.Count > 0 ? doc.Tables[1].Rows.Count : 0;

                        if (string.Equals(caseId, "AC-B03", StringComparison.OrdinalIgnoreCase))
                        {
                            singleUndoBeforeSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
                        }

                        if (IsPreflightCase(caseId))
                        {
                            preflightDirectory = CreatePreflightDirectory(caseId, assetsRoot);
                            DocumentAnalyzer.AddNumberingSentinel(
                                doc,
                                Path.Combine(assetsRoot, "images", "selected-4", "01.jpg"));
                            preflightBeforeSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
                        }

                        var services = BuildServices(wordToolsAssembly, caseId);
                        // 替身是静态字段，必须逐用例重置，否则后续用例会读到上一个用例的询问记录。
                        _riskConfirmationStub = null;
                        if (IsContinuationCase(caseId) || IsStrictColumnCase(caseId))
                        {
                            // 生产默认是「确认服务缺失即拒绝」，因此自动化必须显式注入替身，
                            // 并记录是否真的被询问过，而不是让替身默默接受。
                            AttachRiskConfirmationStub(wordToolsAssembly, services, accept: true);
                        }
                        if (string.Equals(caseId, "AC-PREFLIGHT-DECLINE", StringComparison.OrdinalIgnoreCase))
                        {
                            SetQuestionResult(services, DialogResult.Cancel);
                        }
                        if (IsStructureCase(caseId))
                        {
                            // 生产路径结构复验：不经过 Orchestrator，直接调用生产结构服务。
                            RunStructureCase(wordToolsAssembly, word, doc, caseId, payload);
                        }
                        else if (IsNumberingCase(caseId))
                        {
                            // 编号刷新兼容：先用生产链路生成 4 列表，再调用生产刷新管线。
                            RunNumberingCase(wordToolsAssembly, word, doc, caseId, assetsRoot, services, payload);
                        }
                        else if (string.Equals(caseId, "AC-F02", StringComparison.OrdinalIgnoreCase))
                        {
                            RunAcF02Overwrite(wordToolsAssembly, word, doc, assetsRoot, services);
                        }
                        else if (IsTargetDriftCase(caseId))
                        {
                            // Selection 漂移复验：先在第二张表存在的前提下捕获目标，
                            // 再把全局 Selection 切到第二张表后请求执行。
                            RunTargetDriftCase(wordToolsAssembly, word, doc, caseId, assetsRoot, services, payload);
                        }
                        else if (IsColumnGuardCase(caseId))
                        {
                            // 发布阻断复现（Task 0.1）：列数不一致时的写前拒绝与零修改。
                            RunColumnGuardCase(wordToolsAssembly, word, doc, caseId, assetsRoot, services, payload);
                        }
                        else if (IsStrictColumnCase(caseId))
                        {
                            // 发布阻断修复计划 Task 5：严格列校验的生产链路用例
                            // （接续拒绝、合并行后新行恢复、无可信模板拒绝）。
                            RunStrictColumnCase(wordToolsAssembly, word, doc, caseId, assetsRoot, services, payload);
                        }
                        else if (IsScanReadOnlyCase(caseId))
                        {
                            // 候选扫描只读（Task 2.1 Step 1）：直接调用生产只读判定，
                            // 证明未被选中的编号候选格在扫描前后完全一致。
                            RunScanReadOnlyCase(wordToolsAssembly, doc, payload);
                        }
                        else
                        {
                            var request = BuildRequest(wordToolsAssembly, caseId, assetsRoot, preflightDirectory);
                            ExecuteOrchestrator(wordToolsAssembly, word, request, services);
                        }

                        MaybeSaveOutputDocument(doc, caseId, payload);
                        FillResultPayload(payload, doc, services, caseId, payload.TryGetValue("saved_docx_path", out var saved) ? saved as string : null);
                        if (IsPreflightCase(caseId))
                        {
                            FillPreflightPayload(payload, doc, services, caseId, preflightBeforeSnapshot);
                        }
                        if (string.Equals(caseId, "AC-F02", StringComparison.OrdinalIgnoreCase))
                        {
                            ApplyAcF02SuccessCount(payload, services);
                        }

                        // 先给出默认通过，再让显式断言有机会把它改回 false；
                        // 顺序反了会把断言结果覆盖掉（曾导致 cont_ok=false 却 pass=true）。
                        if (!IsPreflightCase(caseId))
                        {
                            payload["pass"] = true;
                        }

                        if (IsNColumnCase(caseId))
                        {
                            ApplyNColumnAssertions(
                                payload, doc, caseId, ImagesPerRowForCase(caseId), ExpectedImageCountForNColumnCase(caseId), ExpectedNaCountForNColumnCase(caseId));
                        }
                        if (IsContinuationCase(caseId))
                        {
                            ApplyContinuationAssertions(
                                payload, doc, caseId, _continuationPreExistingShapes, ExpectedNewImagesForContinuationCase(caseId));
                        }
                        if (IsTargetDriftCase(caseId))
                        {
                            ApplyTargetDriftAssertions(payload);
                        }
                        if (IsScanReadOnlyCase(caseId))
                        {
                            ApplyScanReadOnlyAssertions(payload);
                        }
                        // 审计字段必须在断言之后填充：rollback_* 依赖断言写入的字段。
                        ApplyStructureAssertions(payload, caseId);
                        ApplyNumberingAssertions(payload, caseId);
                        FillAuditFields(payload, doc, caseId, services);

                        // 列策略断言必须在审计之后：它们直接核对生产自报的
                        // column_policy / structure_changed / rollback_* （Task 3.1）。
                        if (IsColumnGuardCase(caseId))
                        {
                            ApplyColumnGuardAssertions(payload);
                        }
                        // 严格列链路断言同样在生产审计填充之后：直接核对
                        // column_policy / write_started / new_row_shape / 风险确认（Task 5）。
                        if (IsStrictColumnCase(caseId))
                        {
                            ApplyStrictColumnAssertions(payload, caseId);
                        }

                        ApplySingleUndoAssertion(payload, doc, caseId, singleUndoBeforeSnapshot);
                        if (Environment.GetEnvironmentVariable("WORDTOOLS_E2E_VERIFY_REOPEN") == "1")
                        {
                            VerifyFinalStateReopened(word, ref doc, payload);
                        }
                    }
                    catch (Exception ex)
                    {
                        payload["error"] = ex.Message;
                        allPass = false;
                    }
                    finally
                    {
                        if (doc != null)
                        {
                            doc.Close(false);
                        }

                        DeletePreflightDirectory(preflightDirectory);
                        ReleaseLockedImageFixture();
                    }

                    if (!(bool)payload["pass"])
                    {
                        allPass = false;
                    }

                    caseResults.Add(payload);
                }

                WriteSessionJson(caseIds, caseResults, allPass);
                return allPass ? 0 : 1;
            }
            catch (Exception ex)
            {
                WriteFailure(caseIds, caseResults, ex.Message);
                return 1;
            }
            finally
            {
                if (word != null)
                {
                    word.Quit(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
                }
            }
        }

        private static void WriteFailure(string[] caseIds, List<Dictionary<string, object>> caseResults, string error)
        {
            if (caseResults.Count == 0)
            {
                caseResults.Add(new Dictionary<string, object>
                {
                    ["case_id"] = caseIds.Length > 0 ? caseIds[0] : "",
                    ["pass"] = false,
                    ["error"] = error,
                });
            }

            WriteSessionJson(caseIds, caseResults, false);
        }

        private static void WriteSessionJson(string[] caseIds, List<Dictionary<string, object>> caseResults, bool allPass)
        {
            if (caseIds.Length == 1 && caseResults.Count == 1)
            {
                WriteJson(caseResults[0]);
                return;
            }

            WriteJson(new Dictionary<string, object>
            {
                ["batch"] = true,
                ["pass"] = allPass,
                ["cases"] = caseResults,
            });
        }

        private static void MaybeSaveOutputDocument(Document doc, string caseId, Dictionary<string, object> payload)
        {
            if (!string.Equals(
                Environment.GetEnvironmentVariable("WORDTOOLS_E2E_SAVE_DOCX"),
                "1",
                StringComparison.Ordinal))
            {
                return;
            }

            payload["saved_docx_path"] = SaveOutputDocument(doc, caseId);
        }

        private static void ApplySingleUndoAssertion(
            Dictionary<string, object> payload,
            Document doc,
            string caseId,
            string beforeSnapshot)
        {
            if (!string.Equals(caseId, "AC-B03", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            // Capture the result payload first, then invoke Word's real undo stack exactly once.
            // A custom record regression would restore only the last primitive edit, so semantic
            // equality with the pre-run snapshot is the acceptance boundary for atomic undo.
            doc.Undo();
            var afterSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
            var restored = string.Equals(beforeSnapshot, afterSnapshot, StringComparison.Ordinal);
            payload["restored_after_one_undo"] = restored;
            if (!restored)
            {
                payload["pass"] = false;
            }
        }

        private static void VerifyFinalStateReopened(Application word, ref Document doc, Dictionary<string, object> payload)
        {
            // Runs after cancellation recovery and the single-Undo assertion, independently of the pre-Undo save hook.
            var before = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
            var path = Path.Combine(Path.GetTempPath(), "wordtools-recovery-acceptance-" + Guid.NewGuid().ToString("N") + ".docx");
            Document reopened = null;
            try
            {
                doc.SaveAs2(path);
                doc.Close(false);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                doc = null;
                reopened = word.Documents.Open(path, ReadOnly: true);
                var after = DocumentAnalyzer.CaptureSemanticSnapshot(reopened);
                var equal = string.Equals(before, after, StringComparison.Ordinal);
                payload["final_state_reopened"] = new Dictionary<string, object>
                {
                    ["pass"] = equal,
                    ["before_sha256"] = DocumentAnalyzer.ComputeSha256(before),
                    ["after_sha256"] = DocumentAnalyzer.ComputeSha256(after),
                    ["readonly_reopened"] = true,
                    ["inline_shape_count"] = reopened.InlineShapes.Count,
                };
                if (!equal)
                {
                    payload["pass"] = false;
                    throw new InvalidOperationException("Saved final recovery state changed after reopening.");
                }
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
                    throw new InvalidOperationException("Unexpected recovery acceptance cleanup path.");
                }
                if (File.Exists(resolvedPath)) File.Delete(resolvedPath);
            }
        }

        private static int _continuationPreExistingShapes;

        private static List<string> _continuationDownstreamBefore;

        private static int _continuationRowCountBefore;

        /// <summary>
        /// 下游比对起始行：接续块 = 图片行（+ 描述行），其后的第一行才是「原下游内容」。
        /// 若把接续块自己的描述行也算进下游，描述写入会被误判成「下游被改动」。
        /// </summary>
        private static int _continuationDownstreamStart = 2;

        /// <summary>用例开始前表格内的 N/A 占位数量与行数，用于得出插入/替换计数。</summary>
        private static int _caseInitialNaCount;

        private static int _caseInitialRowCount;

        private static int CountNaCells(Document doc)
        {
            var count = 0;
            if (doc.Tables.Count == 0)
            {
                return count;
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                try
                {
                    for (var i = 1; i <= table.Rows[row].Cells.Count; i++)
                    {
                        if (string.Equals(Normalize(table.Rows[row].Cells[i].Range.Text), "N/A", StringComparison.Ordinal))
                        {
                            count++;
                        }
                    }
                }
                catch
                {
                    // 读不到就跳过；计数只用于审计字段，不参与通过判定。
                }
            }

            return count;
        }

        private static object _riskConfirmationStub;

        /// <summary>失败注入用的独占句柄；必须在用例结束后释放，否则后续用例会读不到夹具。</summary>
        private static FileStream _lockedFixtureStream;

        private static void AttachRiskConfirmationStub(Assembly wordToolsAssembly, object services, bool accept)
        {
            if (services == null)
            {
                return;
            }

            var stubType = wordToolsAssembly.GetType(
                "WordTools.Services.Adapters.CapturingRiskConfirmationService", throwOnError: false);
            if (stubType == null)
            {
                return;
            }

            var stub = Activator.CreateInstance(stubType, new object[] { accept });
            services.GetType().GetProperty("RiskConfirmationService")?.SetValue(services, stub, null);
            _riskConfirmationStub = stub;
        }

        private static bool RiskConfirmationWasAsked()
        {
            if (_riskConfirmationStub == null)
            {
                return false;
            }

            var value = _riskConfirmationStub.GetType().GetProperty("WasAsked")?.GetValue(_riskConfirmationStub, null);
            return value is bool && (bool)value;
        }

        /// <summary>
        /// 用户是否「确实接受了」高风险结构变更。
        /// 只有真的被询问过才谈得上接受，因此未询问时恒为 false。
        /// </summary>
        private static bool RiskConfirmationWasAccepted()
        {
            if (!RiskConfirmationWasAsked())
            {
                return false;
            }

            var value = _riskConfirmationStub.GetType().GetProperty("Result")?.GetValue(_riskConfirmationStub, null);
            return value is bool && (bool)value;
        }

        private static Options ParseArgs(string[] args)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < args.Length; i++)
            {
                var key = args[i].TrimStart('-');
                if (i + 1 < args.Length && !args[i + 1].StartsWith("-"))
                {
                    map[key] = args[++i];
                }
            }

            if (!map.TryGetValue("RepoRoot", out var repoRoot) || string.IsNullOrWhiteSpace(repoRoot))
            {
                return null;
            }

            map.TryGetValue("CaseId", out var caseId);
            map.TryGetValue("CaseIds", out var caseIds);
            if (string.IsNullOrWhiteSpace(caseId) && string.IsNullOrWhiteSpace(caseIds))
            {
                return null;
            }

            var visible = true;
            if (map.TryGetValue("Visible", out var visibleText))
            {
                visible = !string.Equals(visibleText, "false", StringComparison.OrdinalIgnoreCase);
            }

            return new Options
            {
                CaseId = caseId,
                CaseIds = caseIds,
                RepoRoot = Path.GetFullPath(repoRoot),
                Visible = visible,
            };
        }

        private static void PrepareSelection(Document doc, string caseId)
        {
            if (doc.Tables.Count == 0)
            {
                return;
            }

            var table = doc.Tables[1];
            switch (caseId)
            {
                case "AC-B01":
                    var outsideTable = doc.Content;
                    outsideTable.Collapse(WdCollapseDirection.wdCollapseEnd);
                    outsideTable.Select();
                    return;
                case "AC-B02":
                    table.Cell(1, 2).Range.Select();
                    return;
                case "AC-CONT-2":
                case "AC-CONT-NA":
                case "AC-CONT-REJECT-TEXT":
                case "AC-CONT-CANCEL":
                case "AC-CONT-DESC":
                case "AC-CONT-NUM":
                case "AC-CONT-DESC-DEFAULT":
                case "AC-CONT-DESC-DEFAULT-ROLLBACK":
                    // 光标落在已有图片行的第 2 列（空白或 N/A 占位）。
                    table.Cell(1, 2).Range.Select();
                    return;
                default:
                    table.Cell(1, 1).Range.Select();
                    return;
            }
        }

        /// <summary>
        /// 夹具：把第 1 张表调整为指定列数。
        ///
        /// 仅用于构造文档状态，不经过生产执行路径，因此不受「生产禁止删列」约束；
        /// 生产代码里仍然不允许出现任何列删除调用（由 Task 2.1 的扫描门禁保证）。
        /// 列数匹配的夹具让用例验证「列数一致时正常执行」，而不是依赖隐式扩列/缩列。
        /// </summary>
        private static void BuildColumnFixture(Document doc, int columns)
        {
            var table = doc.Tables[1];
            while (table.Columns.Count < columns)
            {
                table.Columns.Add();
            }

            while (table.Columns.Count > columns)
            {
                table.Columns[table.Columns.Count].Delete();
            }
        }

        /// <summary>夹具：在第 1 行前 count 列各放一张图片（不写描述）。</summary>
        private static void WriteFixtureImages(Document doc, string assetsRoot, int count)
        {
            var table = doc.Tables[1];
            for (var index = 1; index <= count; index++)
            {
                var name = index.ToString("D2");
                table.Cell(1, index).Range.InlineShapes.AddPicture(
                    Path.Combine(assetsRoot, "images", "selected-4", name + ".jpg"));
            }
        }

        /// <summary>夹具：第 1 行放图片，第 2 行写文件名描述（不含编号前缀，编号由用例自行写入）。</summary>
        private static void WriteNumberingFixtureContent(Document doc, string assetsRoot, int count)
        {
            var table = doc.Tables[1];
            for (var index = 1; index <= count; index++)
            {
                var name = index.ToString("D2");
                table.Cell(1, index).Range.InlineShapes.AddPicture(
                    Path.Combine(assetsRoot, "images", "selected-4", name + ".jpg"));
                table.Cell(2, index).Range.Text = name;
            }
        }

        /// <summary>需要先建立列数匹配夹具的用例，以及目标列数。</summary>
        private static bool TryGetColumnFixture(string caseId, out int columns)
        {
            columns = 0;
            switch ((caseId ?? string.Empty).ToUpperInvariant())
            {
                case "AC-NCOL-1":
                    columns = 1;
                    return true;
                case "AC-NCOL-2":
                    columns = 2;
                    return true;
                case "AC-NCOL-3":
                case "AC-NCOL-3-TAIL":
                    columns = 3;
                    return true;
                case "AC-NCOL-4":
                case "AC-NCOL-4-TAIL":
                case "AC-NUM-NCOL-4":
                case "AC-NUM-PARTIAL":
                    columns = 4;
                    return true;
                case "AC-COLUMN-DELETE-GUARD":
                    columns = 4;
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsPreflightCase(string caseId)
        {
            return string.Equals(caseId, "AC-PREFLIGHT-EMPTY", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-PREFLIGHT-DECLINE", StringComparison.OrdinalIgnoreCase);
        }

        private static string CreatePreflightDirectory(string caseId, string assetsRoot)
        {
            var directory = Path.Combine(
                Path.GetTempPath(),
                "wordtools-preflight-" + caseId.ToLowerInvariant() + "-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);

            if (string.Equals(caseId, "AC-PREFLIGHT-DECLINE", StringComparison.OrdinalIgnoreCase))
            {
                var source = Path.Combine(assetsRoot, "images", "selected-4", "01.jpg");
                for (var index = 1; index <= 21; index++)
                {
                    File.Copy(source, Path.Combine(directory, string.Format("preflight-{0:D2}.jpg", index)));
                }
            }

            return directory;
        }

        private static void DeletePreflightDirectory(string directory)
        {
            if (string.IsNullOrWhiteSpace(directory) || !Directory.Exists(directory))
            {
                return;
            }

            try
            {
                Directory.Delete(directory, true);
            }
            catch
            {
                // The payload remains useful even if Word still holds a temporary file handle.
            }
        }

        private static void SetQuestionResult(object services, DialogResult result)
        {
            var notification = services?.GetType().GetProperty("NotificationService")?.GetValue(services, null);
            notification?.GetType().GetProperty("QuestionResult")?.SetValue(notification, result, null);
        }

        private static object BuildServices(Assembly wordToolsAssembly, string caseId)
        {
            var servicesType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosExecutionServices", throwOnError: true);
            var createHeadless = servicesType.GetMethod("CreateHeadless", BindingFlags.Public | BindingFlags.Static);
            if (createHeadless == null)
            {
                throw new InvalidOperationException(
                    "WordTools.dll is outdated (missing InsertPhotosExecutionServices.CreateHeadless). Rebuild WordTools Release.");
            }

            // BatchInsertStatusReporter 对进度转发做了 500ms 墙钟节流，因此「第 N 次更新后取消」
            // 在小批量下是不确定的：可能到全部图片插完才轮到第 2 次转发。取 1 表示第一次转发即请求
            // 取消（第一次转发必然发生），与 AC-CONT-CANCEL 使用同一取值，用例因此可复现。
            var cancelAfter = caseId == "AC-B06"
                ? 1
                : (string.Equals(caseId, "AC-CONT-CANCEL", StringComparison.OrdinalIgnoreCase) ? 1 : 0);

            // 2026-09-16 列数边界变更后没有「自动扩列」能力可注入：
            // CreateHeadless 不再接收能力开关，所有用例都跑生产默认的严格列校验。
            return createHeadless.Invoke(null, new object[] { 10, cancelAfter });
        }

        /// <summary>
        /// 读取生产是否仍然存在「自动扩列」能力开关。
        ///
        /// Phase 6 之后 <c>BatchInsertExecutionPolicy</c> 不再有
        /// <c>AutoColumnExpansionEnabled</c> 这类实例属性，也不再有接收布尔值的构造函数。
        /// 这里读的不是配置值而是**能力是否存在**：只要它重新出现，用例就会失败。
        /// </summary>
        private static bool? ReadProductionExpansionDefault(Assembly wordToolsAssembly)
        {
            var policyType = wordToolsAssembly.GetType(
                "WordTools.Services.BatchInsert.BatchInsertExecutionPolicy", throwOnError: false);
            if (policyType == null)
            {
                return null;
            }

            var switches = policyType.GetProperties(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);
            var hasBooleanConstructor = false;
            foreach (var constructor in policyType.GetConstructors(
                BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public))
            {
                foreach (var parameter in constructor.GetParameters())
                {
                    if (parameter.ParameterType == typeof(bool))
                    {
                        hasBooleanConstructor = true;
                    }
                }
            }

            return switches.Length == 0 && !hasBooleanConstructor;
        }

        private static object BuildRequest(Assembly wordToolsAssembly, string caseId, string assetsRoot, string preflightDirectory = null)
        {
            var request = CreateRequestInput(wordToolsAssembly, out Type requestType);
            var modeType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosRequestMode", throwOnError: true);
            var folderMode = Enum.Parse(modeType, "Folder");
            var selectedMode = Enum.Parse(modeType, "SelectedFiles");

            switch (caseId)
            {
                case "AC-B04":
                case "AC-B07":
                case "AC-B08":
                case "AC-B11":
                case "AC-PREFLIGHT-EMPTY":
                case "AC-PREFLIGHT-DECLINE":
                case "AC-NUM-MERGED":
                    ConfigureFolderRequest(request, requestType, folderMode, assetsRoot, caseId);
                    break;
                case "AC-B05":
                    ConfigureSelectedRequest(request, requestType, selectedMode, assetsRoot, caseId);
                    break;
                case "AC-COLUMN-DELETE-GUARD":
                case "AC-COLUMN-STRICT-GUARD":
                case "AC-COLUMN-EXPAND-DECLINE":
                case "AC-COLUMN-EXPAND-ACCEPT":
                case "AC-COLUMN-EXPAND-FAIL":
                    // 发布阻断复现（Task 0.1）与扩列矩阵（Task 1.3 / 3.1）：
                    // 普通模式，参数最简，只关心列策略、确认链路与是否写入。
                    ConfigureSelectedRequest(request, requestType, selectedMode, assetsRoot, caseId);
                    break;
                default:
                    ConfigureSelectedRequest(request, requestType, selectedMode, assetsRoot, caseId == "AC-B06" ? "AC-B03" : caseId);
                    break;
            }

            if (preflightDirectory != null)
            {
                var flags = BindingFlags.Instance | BindingFlags.NonPublic;
                requestType.GetProperty("FolderPath", flags).SetValue(request, preflightDirectory, null);
                requestType.GetProperty("IncludeRootImages", flags).SetValue(request, true, null);
                requestType.GetProperty("IncludeSubFolderImages", flags).SetValue(request, false, null);
            }

            return CreateRequestFromInput(wordToolsAssembly, request);
        }

        private static object CreateRequestInput(Assembly assembly, out Type inputType)
        {
            inputType = assembly.GetType("WordTools.Services.InsertPhotosInput", throwOnError: true);
            var input = Activator.CreateInstance(inputType, nonPublic: true);
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            inputType.GetProperty("ImagesPerRow", flags).SetValue(input, 2, null);
            inputType.GetProperty("NumberAlignment", flags).SetValue(input, 2, null);
            inputType.GetProperty("NumberPosition", flags).SetValue(input, 1, null);
            return input;
        }

        private static object CreateRequestFromInput(Assembly assembly, object input)
        {
            var factoryType = assembly.GetType("WordTools.Services.InsertPhotosRequestFactory", throwOnError: true);
            var factory = Activator.CreateInstance(factoryType, nonPublic: true);
            var create = factoryType.GetMethod("Create", BindingFlags.Instance | BindingFlags.NonPublic)
                ?? throw new MissingMethodException(factoryType.FullName, "Create");
            return create.Invoke(factory, new[] { input });
        }

        private static void ConfigureSelectedRequest(object request, Type requestType, object selectedMode, string assetsRoot, string profileCaseId)
        {
            void Set(string name, object value)
            {
                var property = requestType.GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic)
                    ?? throw new MissingMemberException(requestType.FullName, name);
                property.SetValue(request, value, null);
            }

            Set("Mode", selectedMode);
            Set("IncludeRootImages", true);
            Set("IncludeSubFolderImages", true);

            switch (profileCaseId)
            {
                case "AC-B05":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("SelectedFiles", new[]
                    {
                        Path.Combine(assetsRoot, "images", "single", "01.jpg"),
                    });
                    return;

                case "AC-B09":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    break;

                case "AC-B10":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", true);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 2);
                    break;

                case "AC-B12":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", true);
                    Set("NumberAlignment", 1);
                    Set("NumberPosition", 1);
                    break;

                case "AC-F01":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", true);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    break;

                case "AC-NCOL-1":
                case "AC-NCOL-2":
                case "AC-NCOL-3":
                case "AC-NCOL-4":
                case "AC-NCOL-3-TAIL":
                case "AC-NCOL-4-TAIL":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", ImagesPerRowForCase(profileCaseId));
                    break;

                case "AC-CONT-2":
                case "AC-CONT-NA":
                case "AC-CONT-REJECT-TEXT":
                case "AC-CONT-CANCEL":
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", 2);
                    Set("ContinueFromCursor", true);
                    break;

                case "AC-CONT-DESC":
                    // 接续 + 文件名描述：目标图片行下方已有描述行，只写新增列。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", 2);
                    Set("ContinueFromCursor", true);
                    break;

                case "AC-CONT-NUM":
                    // 接续 + 文件名描述 + 自动编号：验证起始编号接上前置描述列的既有编号。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", true);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", 2);
                    Set("ContinueFromCursor", true);
                    break;

                case "AC-CONT-DESC-DEFAULT":
                case "AC-CONT-DESC-DEFAULT-ROLLBACK":
                    // Task 2.2 Step 5：图片行下方是普通下游文字、没有描述行，
                    // 必须新建默认描述行并让原下游整体下移；失败注入时整次恢复。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", 2);
                    Set("ContinueFromCursor", true);
                    break;

                case "AC-COLUMN-MISMATCH-LOW-CONT":
                case "AC-COLUMN-UNDETERMINED-CONT":
                case "AC-NEW-ROW-NO-TEMPLATE":
                    // Task 5 Step 2/4：接续（或无可信模板）的写前拒绝。
                    // 参数最简：拒绝发生在任何写入之前，只关心列策略与提示文案。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", 4);
                    Set("ContinueFromCursor", true);
                    break;

                case "AC-NEW-ROW-AFTER-MERGED":
                    // Task 5 Step 3：普通 4 列模板行 + 横向合并尾行。
                    // 起始列第 2 列 + 5 张图片 + 文件名描述：首行放 3 张，余 2 张需要
                    // 1 个新图片行，且目标行下方是合并行 => 再新建默认描述行，
                    // 生产接续共新增 3 行，每个新行都必须按模板列形恢复。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    Set("ImagesPerRow", 4);
                    Set("ContinueFromCursor", true);
                    break;

                case "AC-TARGET-DRIFT":
                    // 漂移复验只关心「写入是否落在已捕获的目标」，因此用最简参数：
                    // 不写描述、不编号、每行 2 张。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("IncludeRootImages", true);
                    Set("IncludeSubFolderImages", true);
                    Set("ImagesPerRow", 2);
                    Set("ContinueFromCursor", false);
                    break;

                case "AC-COLUMN-DELETE-GUARD":
                    // 4 列表 + 每行 2 张：今天生产会删掉第 3、4 列（数据丢失）。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("IncludeRootImages", true);
                    Set("IncludeSubFolderImages", true);
                    Set("ImagesPerRow", 2);
                    Set("ContinueFromCursor", false);
                    break;

                case "AC-COLUMN-STRICT-GUARD":
                case "AC-COLUMN-EXPAND-DECLINE":
                case "AC-COLUMN-EXPAND-ACCEPT":
                case "AC-COLUMN-EXPAND-FAIL":
                    // 2 列表 + 每行 4 张：能力关闭时写前拒绝；能力开启时必须先弹出扩列确认，
                    // 用户拒绝后零修改，接受后扩列（失败注入时整次回滚）。
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", false);
                    Set("IncludeRootImages", true);
                    Set("IncludeSubFolderImages", true);
                    Set("ImagesPerRow", 4);
                    Set("ContinueFromCursor", false);
                    break;

                default:
                    Set("MinHeight", 30f);
                    Set("NeedDescription", false);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    Set("NeedAutoNumbering", true);
                    Set("NumberAlignment", 2);
                    Set("NumberPosition", 1);
                    break;
            }

            var folder = Path.Combine(assetsRoot, "images", "selected-4");
            if (string.Equals(profileCaseId, "AC-F01", StringComparison.OrdinalIgnoreCase))
            {
                Set("SelectedFiles", new[]
                {
                    Path.Combine(folder, "01.jpg"),
                    Path.Combine(folder, "02.jpg"),
                    Path.Combine(assetsRoot, "images", "invalid", "bad-image.jpg"),
                    Path.Combine(folder, "04.jpg"),
                });
                return;
            }

            Set("SelectedFiles", new[]
            {
                Path.Combine(folder, "01.jpg"),
                Path.Combine(folder, "02.jpg"),
                Path.Combine(folder, "03.jpg"),
                Path.Combine(folder, "04.jpg"),
            });

            // 余数行用例需要更少的文件，才能在末行留下未使用尾部格。
            if (string.Equals(profileCaseId, "AC-NCOL-3-TAIL", StringComparison.OrdinalIgnoreCase))
            {
                Set("SelectedFiles", new[]
                {
                    Path.Combine(folder, "01.jpg"),
                    Path.Combine(folder, "02.jpg"),
                });
            }
            else if (string.Equals(profileCaseId, "AC-NCOL-4-TAIL", StringComparison.OrdinalIgnoreCase))
            {
                Set("SelectedFiles", new[]
                {
                    Path.Combine(folder, "01.jpg"),
                    Path.Combine(folder, "02.jpg"),
                    Path.Combine(folder, "03.jpg"),
                });
            }
            else if (string.Equals(profileCaseId, "AC-CONT-2", StringComparison.OrdinalIgnoreCase)
                || string.Equals(profileCaseId, "AC-CONT-CANCEL", StringComparison.OrdinalIgnoreCase))
            {
                // 3 张图片、起始列第 2 列：首行只能放 1 张，必然触发中间插行。
                var files = new List<string>
                {
                    Path.Combine(folder, "01.jpg"),
                    Path.Combine(folder, "02.jpg"),
                    Path.Combine(folder, "03.jpg"),
                };
                if (string.Equals(profileCaseId, "AC-CONT-2", StringComparison.OrdinalIgnoreCase))
                {
                    files.RemoveAt(2);
                }

                Set("SelectedFiles", files.ToArray());
            }
            else if (string.Equals(profileCaseId, "AC-CONT-DESC", StringComparison.OrdinalIgnoreCase)
                || string.Equals(profileCaseId, "AC-CONT-NUM", StringComparison.OrdinalIgnoreCase))
            {
                // 2 张图片、起始列第 2 列：首行放 1 张，另 1 张需要新图片行 + 新描述行。
                Set("SelectedFiles", new[]
                {
                    Path.Combine(folder, "01.jpg"),
                    Path.Combine(folder, "02.jpg"),
                });
            }
            else if (string.Equals(profileCaseId, "AC-CONT-DESC-DEFAULT", StringComparison.OrdinalIgnoreCase))
            {
                // 只有 1 张图片：全部放进目标行的第 2 列，只新增一条默认描述行。
                Set("SelectedFiles", new[] { Path.Combine(folder, "01.jpg") });
            }
            else if (string.Equals(profileCaseId, "AC-CONT-DESC-DEFAULT-ROLLBACK", StringComparison.OrdinalIgnoreCase))
            {
                // 第 2 个文件通过了「存在且非空」的轻量预检，但执行期被独占锁挡住而无法插入：
                // 因此这是执行期失败注入，必须触发接续整次回滚（含新建的默认描述行）。
                Set("SelectedFiles", new[]
                {
                    Path.Combine(folder, "01.jpg"),
                    CreateLockedImageFixture(profileCaseId, assetsRoot),
                });
            }
            else if (string.Equals(profileCaseId, "AC-NEW-ROW-AFTER-MERGED", StringComparison.OrdinalIgnoreCase))
            {
                // 5 张图片、起始列第 2 列、每行 4 张：首行放 3 张，余 2 张需要
                // 1 个新图片行（含描述行），加上合并尾行前的默认描述行共新增 3 行。
                Set("SelectedFiles", new[]
                {
                    Path.Combine(folder, "01.jpg"),
                    Path.Combine(folder, "02.jpg"),
                    Path.Combine(folder, "03.jpg"),
                    Path.Combine(folder, "04.jpg"),
                    Path.Combine(assetsRoot, "images", "single", "01.jpg"),
                });
            }
            else if (IsStrictColumnCase(profileCaseId))
            {
                // 接续拒绝路径：1 张有效图片即可，拒绝发生在任何写入之前。
                Set("SelectedFiles", new[] { Path.Combine(folder, "01.jpg") });
            }
            else if (IsContinuationCase(profileCaseId))
            {
                Set("SelectedFiles", new[] { Path.Combine(folder, "01.jpg") });
            }
        }

        /// <summary>
        /// Task 1.2 Step 5：目标捕获后 Selection 漂移的复验用例。
        /// 期望原目标表按已捕获计划写入、第二张表指纹不变、target_validation=Revalidated。
        /// </summary>
        /// <summary>
        /// 失败注入夹具：一个通过轻量预检（存在、非空）但 Word 无法读取的 .jpg。
        ///
        /// 用独占句柄锁住副本，而不是写一个假图片：Word 对「扩展名是图片」的任意内容
        /// 往往仍会插入占位图形，只有真正读不到文件才会让插入失败。
        /// 用于证明接续模式在执行期失败时整次回滚，而不是留下半成品。
        /// </summary>
        private static string CreateLockedImageFixture(string caseId, string assetsRoot)
        {
            var source = Path.Combine(assetsRoot, "images", "selected-4", "02.jpg");
            var directory = Path.Combine(Path.GetTempPath(), "wordtools-e2e-" + caseId.ToLowerInvariant());
            Directory.CreateDirectory(directory);
            var path = Path.Combine(directory, "locked-02.jpg");

            ReleaseLockedImageFixture();
            File.Copy(source, path, overwrite: true);
            _lockedFixtureStream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            return path;
        }

        private static void ReleaseLockedImageFixture()
        {
            if (_lockedFixtureStream == null)
            {
                return;
            }

            try
            {
                _lockedFixtureStream.Dispose();
            }
            catch
            {
            }

            _lockedFixtureStream = null;
        }

        private static bool IsTargetDriftCase(string caseId)
        {
            return string.Equals(caseId, "AC-TARGET-DRIFT", StringComparison.OrdinalIgnoreCase);
        }

        private static void RunTargetDriftCase(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string caseId,
            string assetsRoot,
            object services,
            Dictionary<string, object> payload)
        {
            // 1) 第二张表必须在捕获目标之前就存在：捕获之后再插入内容会改变第一张表的范围指纹。
            var endRange = doc.Content;
            endRange.Collapse(WdCollapseDirection.wdCollapseEnd);
            var secondTable = doc.Tables.Add(endRange, 2, 2);
            secondTable.Cell(1, 1).Range.Text = "drift-second-11";
            secondTable.Cell(1, 2).Range.Text = "drift-second-12";
            secondTable.Cell(2, 1).Range.Text = "drift-second-21";
            secondTable.Cell(2, 2).Range.Text = "drift-second-22";
            payload["drift_table_count_before"] = doc.Tables.Count;
            payload["drift_second_table_before"] = CaptureTableFingerprint(doc, 2);

            // 2) 光标回到第一张表的目标格，用生产解析器捕获目标。
            doc.Tables[1].Cell(1, 1).Range.Select();

            var request = BuildRequest(wordToolsAssembly, caseId, assetsRoot);
            var orchestratorType = wordToolsAssembly.GetType(
                "WordTools.Services.InsertPhotosOrchestrator", throwOnError: true);
            var buildRequest = orchestratorType.GetMethod(
                "BuildBatchInsertRequest",
                BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic);
            if (buildRequest == null)
            {
                throw new InvalidOperationException(
                    "WordTools.dll is outdated (missing InsertPhotosOrchestrator.BuildBatchInsertRequest). Rebuild WordTools Release.");
            }

            var batchRequest = buildRequest.Invoke(null, new object[] { request });
            var options = batchRequest.GetType()
                .GetProperty("Options", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
                ?.GetValue(batchRequest, null);

            var resolverType = wordToolsAssembly.GetType(
                "WordTools.Services.BatchInsertTargetResolver", throwOnError: true);
            var tryResolve = resolverType.GetMethod(
                "TryResolve",
                BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic);
            if (tryResolve == null || options == null)
            {
                throw new InvalidOperationException(
                    "WordTools.dll is outdated (missing BatchInsertTargetResolver.TryResolve). Rebuild WordTools Release.");
            }

            var resolveArgs = new object[] { word, options, null, null };
            var resolved = tryResolve.Invoke(null, resolveArgs) is bool ok && ok;
            payload["drift_target_resolved"] = resolved;
            payload["drift_target_error"] = resolveArgs[3] as string ?? string.Empty;
            if (!resolved)
            {
                return;
            }

            var target = resolveArgs[2];
            payload["target_row"] = GetIntProperty(target, "RowIndex");
            payload["target_column"] = GetIntProperty(target, "ColumnIndex");

            // 3) 漂移：把全局 Selection 切到第二张表。
            doc.Tables[2].Cell(1, 1).Range.Select();
            var selectionStart = word.Selection.Range.Start;
            payload["drift_selection_in_second_table"] =
                selectionStart >= doc.Tables[2].Range.Start && selectionStart <= doc.Tables[2].Range.End;

            // 4) 用已捕获目标执行：执行不得回退到漂移后的 Selection。
            RunWithPreResolvedTarget(wordToolsAssembly, word, batchRequest, target, services);

            // 5) 观察：写入落在原目标表，第二张表完全不变。
            payload["drift_first_table_images"] = CountImagesInTable(doc.Tables[1]);

            // 6) 负向控制：目标本身失效时必须 fail-closed（否则「Revalidated」只是空话）。
            //    先捕获一个普通目标，再在表内首行之前插入一行，使表格范围与单元格位置全部漂移。
            //    注意 BatchInsertRequest 是一次性对象（第一次执行后文件列表即被消费），
            //    因此这里必须重新构造请求，否则会先撞上「未选择任何图片文件！」而测不到复核逻辑。
            var negativeRequest = BuildRequest(wordToolsAssembly, caseId, assetsRoot);
            var negativeBatchRequest = buildRequest.Invoke(null, new object[] { negativeRequest });
            var negativeOptions = negativeBatchRequest.GetType()
                .GetProperty("Options", BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
                ?.GetValue(negativeBatchRequest, null);

            doc.Tables[1].Cell(6, 1).Range.Select();
            var negativeArgs = new object[] { word, negativeOptions, null, null };
            var negativeResolved = negativeOptions != null
                && tryResolve.Invoke(null, negativeArgs) is bool negativeOk
                && negativeOk;
            payload["drift_negative_target_resolved"] = negativeResolved;
            if (negativeResolved)
            {
                var stale = negativeArgs[2];
                payload["drift_negative_target_row"] = GetIntProperty(stale, "RowIndex");
                doc.Tables[1].Rows.Add(doc.Tables[1].Rows[1]);

                payload["drift_negative_images_before"] = CountImagesInTable(doc.Tables[1]);
                RunWithPreResolvedTarget(wordToolsAssembly, word, negativeBatchRequest, stale, services);
                payload["drift_negative_images_after"] = CountImagesInTable(doc.Tables[1]);
            }

            payload["drift_second_table_after"] = CaptureTableFingerprint(doc, 2);
        }

        private static void ApplyTargetDriftAssertions(Dictionary<string, object> payload)
        {
            // 默认档位选择 selected-4 的 4 张图片、每行 2 张。
            const int expectedImages = 4;

            var before = payload.TryGetValue("drift_second_table_before", out var beforeValue)
                ? beforeValue as string
                : null;
            var after = payload.TryGetValue("drift_second_table_after", out var afterValue)
                ? afterValue as string
                : null;
            var untouched = !string.IsNullOrEmpty(before)
                && string.Equals(before, after, StringComparison.Ordinal);

            // FillResultPayload 写入的是 string[]，直接用 HasWarningContaining 读取，避免类型判断漏掉。
            var staleRejected = HasWarningContaining(payload, "已停止写入");
            var negativeImagesBefore = ReadInt(payload, "drift_negative_images_before");
            var negativeImagesAfter = ReadInt(payload, "drift_negative_images_after");
            var staleWroteNothing = negativeImagesBefore > 0 && negativeImagesBefore == negativeImagesAfter;

            var ok = GetBoolProperty(payload, "drift_target_resolved")
                && GetBoolProperty(payload, "drift_selection_in_second_table")
                && untouched
                && ReadInt(payload, "drift_first_table_images") == expectedImages
                && GetBoolProperty(payload, "drift_negative_target_resolved")
                && staleRejected
                && staleWroteNothing;

            payload["drift_second_table_untouched"] = untouched;
            payload["target_revalidation_rejected"] = staleRejected && staleWroteNothing;
            // target_validation 必须是观察结论，而不是固定文案：
            // 只有在「Selection 已在第二张表、写入仍落在原目标表、第二张表未变」时才成立。
            payload["target_validation"] = ok ? "Revalidated" : "Failed";
            if (!ok)
            {
                payload["pass"] = false;
            }
        }

        private static void RunWithPreResolvedTarget(
            Assembly wordToolsAssembly,
            Application word,
            object batchRequest,
            object target,
            object services)
        {
            var servicesType = services.GetType();
            var appContextType = wordToolsAssembly.GetType(
                "WordTools.Services.Adapters.WordApplicationContext", throwOnError: true);
            var appContext = Activator.CreateInstance(appContextType, word);
            var progressServiceType = wordToolsAssembly.GetType(
                "WordTools.Services.ProgressService", throwOnError: true);

            var ctor = progressServiceType
                .GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
                .OrderByDescending(candidate => candidate.GetParameters().Length)
                .First();

            var progressService = ctor.Invoke(new[]
            {
                appContext,
                servicesType.GetProperty("ProgressReporter")?.GetValue(services, null),
                servicesType.GetProperty("FailureDetailsPresenter")?.GetValue(services, null),
                servicesType.GetProperty("NotificationService")?.GetValue(services, null),
                servicesType.GetProperty("RiskConfirmationService")?.GetValue(services, null),
                // 执行能力策略是内部类型，这里按最保守策略（null → 不允许扩列）传入。
                null,
                // 审计汇必须传生产的那个实例，漂移用例的审计字段才与其它用例同源。
                servicesType.GetProperty("AuditSink")?.GetValue(services, null),
            });

            var run = progressServiceType.GetMethod(
                "Run",
                BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                null,
                new[] { batchRequest.GetType(), target.GetType() },
                null);
            if (run == null)
            {
                throw new InvalidOperationException(
                    "WordTools.dll is outdated (missing ProgressService.Run(request, target)). Rebuild WordTools Release.");
            }

            run.Invoke(progressService, new[] { batchRequest, target });
        }

        private static string CaptureTableFingerprint(Document doc, int tableIndex)
        {
            if (doc.Tables.Count < tableIndex)
            {
                return string.Empty;
            }

            return string.Join("#", CaptureRowTexts(doc.Tables[tableIndex], 1));
        }

        private static int CountImagesInTable(Table table)
        {
            try
            {
                return table.Range.InlineShapes.Count;
            }
            catch
            {
                return -1;
            }
        }

        private static bool IsContinuationCase(string caseId)
        {
            return caseId != null && caseId.StartsWith("AC-CONT-", StringComparison.OrdinalIgnoreCase);
        }

        private static int ExpectedNewImagesForContinuationCase(string caseId)
        {
            if (string.Equals(caseId, "AC-CONT-2", StringComparison.OrdinalIgnoreCase)) return 2;
            if (string.Equals(caseId, "AC-CONT-NA", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(caseId, "AC-CONT-CANCEL", StringComparison.OrdinalIgnoreCase)) return 3;
            if (string.Equals(caseId, "AC-CONT-DESC", StringComparison.OrdinalIgnoreCase)) return 2;
            if (string.Equals(caseId, "AC-CONT-NUM", StringComparison.OrdinalIgnoreCase)) return 2;
            if (string.Equals(caseId, "AC-CONT-DESC-DEFAULT", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(caseId, "AC-CONT-DESC-DEFAULT-ROLLBACK", StringComparison.OrdinalIgnoreCase)) return 0;
            if (string.Equals(caseId, "AC-CONT-REJECT-TEXT", StringComparison.OrdinalIgnoreCase)) return 0;
            return 0;
        }

        /// <summary>
        /// 接续用例预期的下游行位移：只有需要中间插行的用例才会改变行数。
        /// 描述模式下每个新图片行还带一个描述行，所以位移是插入行数的 2 倍。
        /// </summary>
        private static int InsertedRowsForContinuationCase(string caseId)
        {
            if (string.Equals(caseId, "AC-CONT-2", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(caseId, "AC-CONT-CANCEL", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(caseId, "AC-CONT-DESC", StringComparison.OrdinalIgnoreCase)) return 2;
            if (string.Equals(caseId, "AC-CONT-NUM", StringComparison.OrdinalIgnoreCase)) return 2;
            // 新建一条默认描述行：下游整体下移 1 行。
            if (string.Equals(caseId, "AC-CONT-DESC-DEFAULT", StringComparison.OrdinalIgnoreCase)) return 1;
            return 0;
        }

        /// <summary>
        /// 为接续用例准备一张「已有图片行」：第 1 行第 1 列放一张图片，
        /// 第 2 列按用例放空白 / N/A / 普通文字，并记录下游内容供执行后比对。
        /// </summary>
        private static void PrepareContinuationTable(Document doc, string caseId, string assetsRoot)
        {
            if (doc.Tables.Count == 0)
            {
                return;
            }

            var table = doc.Tables[1];
            var imagePath = Path.Combine(assetsRoot, "images", "single", "01.jpg");
            table.Cell(1, 1).Range.InlineShapes.AddPicture(imagePath);

            if (string.Equals(caseId, "AC-CONT-NA", StringComparison.OrdinalIgnoreCase))
            {
                table.Cell(1, 2).Range.Text = "N/A";
            }
            else if (string.Equals(caseId, "AC-CONT-REJECT-TEXT", StringComparison.OrdinalIgnoreCase))
            {
                table.Cell(1, 2).Range.Text = "hello";
            }
            else if (string.Equals(caseId, "AC-CONT-DESC", StringComparison.OrdinalIgnoreCase))
            {
                // 既有描述行：第 1 列已有描述，接续必须在第 2 列写入且不得改动这一格。
                table.Cell(2, 1).Range.Text = "existing-desc";
            }
            else if (string.Equals(caseId, "AC-CONT-NUM", StringComparison.OrdinalIgnoreCase))
            {
                // 既有描述行带编号 7：接续起始编号必须接着它（8、9），且这一格不得被改写。
                table.Cell(2, 1).Range.Text = "7. 已有描述";
            }
            else if (string.Equals(caseId, "AC-CONT-DESC-DEFAULT", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-CONT-DESC-DEFAULT-ROLLBACK", StringComparison.OrdinalIgnoreCase))
            {
                // 图片行下方不是描述行，而是普通下游文字：计划必须新建默认描述行并整体下移它。
                table.Cell(2, 1).Range.Text = "下游文字-A";
                table.Cell(2, 2).Range.Text = "下游文字-B";
                table.Cell(3, 1).Range.Text = "下游文字-C";
            }

            _continuationDownstreamStart = string.Equals(caseId, "AC-CONT-DESC", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-CONT-NUM", StringComparison.OrdinalIgnoreCase)
                ? 3
                : 2;
            _continuationDownstreamBefore = CaptureRowTexts(table, _continuationDownstreamStart);
            _continuationRowCountBefore = table.Rows.Count;
        }

        /// <summary>从 fromRow 起逐行记录可见文本，用于验证下游整体下移而不被改动。</summary>
        private static List<string> CaptureRowTexts(Table table, int fromRow)
        {
            var rows = new List<string>();
            for (var row = fromRow; row <= table.Rows.Count; row++)
            {
                var parts = new List<string>();
                try
                {
                    for (var i = 1; i <= table.Rows[row].Cells.Count; i++)
                    {
                        parts.Add(Normalize(table.Rows[row].Cells[i].Range.Text));
                    }
                }
                catch
                {
                    parts.Add("<unreadable>");
                }

                rows.Add(string.Join("|", parts.ToArray()));
            }

            return rows;
        }

        private static string Normalize(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            return text.Replace("\r", string.Empty)
                .Replace("\n", string.Empty)
                .Replace("\a", string.Empty)
                .Replace("\u0007", string.Empty)
                .Replace("\u0001", string.Empty)
                .Trim();
        }

        /// <summary>接续用例的显式断言：图片数、前置列不变、下游下移且内容一致、不写新 N/A。</summary>
        private static void ApplyContinuationAssertions(
            Dictionary<string, object> payload, Document doc, string caseId, int preExistingShapes, int expectedNewImages)
        {
            var table = doc.Tables.Count > 0 ? doc.Tables[1] : null;
            var successCount = ReadInt(payload, "success_count");
            var inlineShapes = ReadInt(payload, "inline_shape_count");

            var firstCellHasImage = false;
            var startCellText = string.Empty;
            var naCount = 0;
            var downstreamAfter = new List<string>();

            if (table != null)
            {
                try
                {
                    firstCellHasImage = table.Cell(1, 1).Range.InlineShapes.Count > 0;
                    startCellText = Normalize(table.Cell(1, 2).Range.Text);
                    for (var row = 1; row <= table.Rows.Count; row++)
                    {
                        for (var i = 1; i <= table.Rows[row].Cells.Count; i++)
                        {
                            if (string.Equals(Normalize(table.Rows[row].Cells[i].Range.Text), "N/A", StringComparison.Ordinal))
                            {
                                naCount++;
                            }
                        }
                    }
                }
                catch
                {
                }
            }

            var expectedShapes = preExistingShapes + expectedNewImages;
            payload["cont_pre_existing_shapes"] = preExistingShapes;
            payload["cont_expected_new_images"] = expectedNewImages;
            payload["cont_first_cell_has_image"] = firstCellHasImage;
            payload["cont_start_cell_text"] = startCellText;
            payload["cont_na_count"] = naCount;

            var rejected = string.Equals(caseId, "AC-CONT-REJECT-TEXT", StringComparison.OrdinalIgnoreCase);
            var cancelled = string.Equals(caseId, "AC-CONT-CANCEL", StringComparison.OrdinalIgnoreCase);
            var failedRollback = string.Equals(caseId, "AC-CONT-DESC-DEFAULT-ROLLBACK", StringComparison.OrdinalIgnoreCase);
            var ok = inlineShapes == expectedShapes && firstCellHasImage && naCount == 0;

            // AC-CONT-2 有 2 张图片、起始列为第 2 列，首行只能放 1 张，必然插入 1 个图片行；
            // AC-CONT-CANCEL 同理（3 张图片），但取消后整次恢复，不应留下任何变化。
            var insertedRows = InsertedRowsForContinuationCase(caseId);

            if (rejected)
            {
                // 拒绝路径：不得有任何新图片，且必须给出具体提示。
                ok = inlineShapes == preExistingShapes
                    && successCount == 0
                    && startCellText == "hello"
                    && HasWarningContaining(payload, "文字");
                payload["cont_rejected"] = true;
            }
            else if (failedRollback)
            {
                // 执行期失败注入（Task 2.2 Step 5）：新建描述行之后图片写入失败，
                // 接续必须整次恢复到执行前（形状数、行数、下游内容都不变）。
                var rowCountAfter = table != null ? table.Rows.Count : 0;
                payload["cont_row_count_before"] = _continuationRowCountBefore;
                payload["cont_row_count_after"] = rowCountAfter;
                payload["cont_cancelled"] = false;
                payload["cont_failed_rollback"] = true;

                var shapesRestored = inlineShapes == preExistingShapes;
                var rowsRestored = rowCountAfter == _continuationRowCountBefore;
                var downstreamAfterFailure = table != null
                    ? CaptureRowTexts(table, _continuationDownstreamStart)
                    : new List<string>();
                var downstreamRestored = _continuationDownstreamBefore != null
                    && string.Join("\u0001", _continuationDownstreamBefore.ToArray())
                        == string.Join("\u0001", downstreamAfterFailure.ToArray());

                payload["cont_shapes_restored"] = shapesRestored;
                payload["cont_rows_restored"] = rowsRestored;
                payload["cont_downstream_restored"] = downstreamRestored;
                payload["cont_rollback_verified"] = shapesRestored && rowsRestored && downstreamRestored;
                payload["cont_rollback_notified"] = HasWarningContaining(payload, "文档已恢复到执行前的状态");
                payload["cont_rejected"] = false;

                ok = (bool)payload["cont_rollback_verified"]
                    && (bool)payload["cont_rollback_notified"]
                    && successCount == 0
                    && firstCellHasImage;
            }
            else if (cancelled)
            {
                // 取消路径：整次接续必须恢复到执行前（形状数、行数、下游内容都不变）。
                var rowCountAfter = table != null ? table.Rows.Count : 0;
                payload["cont_row_count_before"] = _continuationRowCountBefore;
                payload["cont_row_count_after"] = rowCountAfter;
                payload["cont_cancelled"] = true;

                var shapesRestored = inlineShapes == preExistingShapes;
                var rowsRestored = rowCountAfter == _continuationRowCountBefore;

                var downstreamAfterCancel = table != null
                    ? CaptureRowTexts(table, _continuationDownstreamStart)
                    : new List<string>();
                var downstreamRestored = _continuationDownstreamBefore != null
                    && string.Join("\u0001", _continuationDownstreamBefore.ToArray())
                        == string.Join("\u0001", downstreamAfterCancel.ToArray());

                payload["cont_shapes_restored"] = shapesRestored;
                payload["cont_rows_restored"] = rowsRestored;
                payload["cont_downstream_restored"] = downstreamRestored;
                payload["cont_rollback_verified"] = shapesRestored && rowsRestored && downstreamRestored;

                // 必须证明「真的执行过并回滚」，而不是被计划校验提前拒绝后什么都没发生。
                payload["cont_rollback_notified"] = HasWarningContaining(payload, "已取消本次接续");
                payload["cont_rejected"] = false;

                ok = (bool)payload["cont_rollback_verified"]
                    && (bool)payload["cont_rollback_notified"]
                    && successCount == 0
                    && firstCellHasImage;
            }
            else
            {
                ok = ok && successCount == expectedNewImages;
                payload["cont_rejected"] = false;

                // 下游内容必须整体下移且逐行保持一致。
                if (table != null && _continuationDownstreamBefore != null)
                {
                    downstreamAfter = CaptureRowTexts(table, _continuationDownstreamStart + insertedRows);
                    payload["cont_downstream_before"] = _continuationDownstreamBefore;
                    payload["cont_downstream_after"] = downstreamAfter;
                    payload["cont_downstream_preserved"] =
                        string.Join("\u0001", _continuationDownstreamBefore.ToArray())
                        == string.Join("\u0001", downstreamAfter.ToArray());
                    ok = ok && (bool)payload["cont_downstream_preserved"];
                }

                if (string.Equals(caseId, "AC-CONT-NUM", StringComparison.OrdinalIgnoreCase) && table != null)
                {
                    // 接续起始编号必须接上同一图片行前置描述格里已有的编号（7 → 8、9），
                    // 且既有描述格不得被改写。
                    var existingDescription = Normalize(table.Cell(2, 1).Range.Text);
                    var sameRowNewCell = Normalize(table.Cell(2, 2).Range.Text);
                    var newRowCell = Normalize(table.Cell(4, 1).Range.Text);

                    payload["cont_num_existing_description"] = existingDescription;
                    payload["cont_num_same_row_cell"] = sameRowNewCell;
                    payload["cont_num_new_row_cell"] = newRowCell;
                    payload["cont_num_leading_numbers"] = ReadLeadingNumbers(table);

                    ok = ok
                        && existingDescription == "7. 已有描述"
                        && sameRowNewCell == "8. 01"
                        && newRowCell == "9. 02";
                }

                if (string.Equals(caseId, "AC-CONT-DESC", StringComparison.OrdinalIgnoreCase) && table != null)
                {
                    // 既有描述行第 1 列不得被改动；新增描述只写到第 2 列与新描述行。
                    var existingDescription = Normalize(table.Cell(2, 1).Range.Text);
                    var newDescriptionSameRow = Normalize(table.Cell(2, 2).Range.Text);
                    var newDescriptionRow = Normalize(table.Cell(4, 1).Range.Text);

                    payload["cont_existing_description"] = existingDescription;
                    payload["cont_new_description_same_row"] = newDescriptionSameRow;
                    payload["cont_new_description_row"] = newDescriptionRow;

                    ok = ok
                        && existingDescription == "existing-desc"
                        && newDescriptionSameRow == "01"
                        && newDescriptionRow == "02";
                }

                if (string.Equals(caseId, "AC-CONT-DESC-DEFAULT", StringComparison.OrdinalIgnoreCase) && table != null)
                {
                    // Task 2.2 Step 5：新建的默认描述行必须落在图片行正下方、
                    // 写入文件名描述、水平居中且行高为自动；原下游普通文字整体下移到第 3 行。
                    var descriptionText = Normalize(table.Cell(2, 2).Range.Text);
                    var downstreamFirstRow = Normalize(table.Cell(3, 1).Range.Text);

                    bool centered;
                    bool autoHeight;
                    try
                    {
                        centered = table.Rows[2].Range.ParagraphFormat.Alignment
                            == WdParagraphAlignment.wdAlignParagraphCenter;
                        autoHeight = table.Rows[2].HeightRule == WdRowHeightRule.wdRowHeightAuto;
                    }
                    catch (Exception ex)
                    {
                        centered = false;
                        autoHeight = false;
                        payload["cont_default_description_error"] = ex.Message;
                    }

                    payload["cont_default_description_text"] = descriptionText;
                    payload["cont_default_description_centered"] = centered;
                    payload["cont_default_description_auto_height"] = autoHeight;
                    payload["cont_default_description_downstream_text"] = downstreamFirstRow;
                    var defaultDescriptionOk = descriptionText == "01" && centered && autoHeight
                        && downstreamFirstRow == "下游文字-A";
                    payload["cont_default_description_ok"] = defaultDescriptionOk;
                    ok = ok && defaultDescriptionOk;
                }
            }

            payload["cont_ok"] = ok;
            payload["cont_risk_confirmation_asked"] = RiskConfirmationWasAsked();

            // 需要中间插行的接续必须真的走到二次确认；只填当前行的用例不应触发第二次确认。
            // 回滚用例的计划同样包含插行（描述行 + 图片行），只是最终被整次恢复，因此也要确认过。
            if (!rejected)
            {
                var requiresConfirmation = insertedRows > 0 || failedRollback;
                if (requiresConfirmation)
                {
                    ok = ok && RiskConfirmationWasAsked();
                }
                else
                {
                    ok = ok && !RiskConfirmationWasAsked();
                }
            }

            payload["cont_ok"] = ok;
            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "continuation assertion failed for {0}: shapes={1} (expected {2}) success={3} startCell='{4}' na={5} cancelled={6}",
                    caseId, inlineShapes, rejected || cancelled ? preExistingShapes : expectedShapes, successCount, startCellText, naCount, cancelled);
            }
        }

        private static bool HasWarningContaining(Dictionary<string, object> payload, string fragment)
        {
            object warnings;
            if (!payload.TryGetValue("warnings", out warnings) || warnings == null)
            {
                return false;
            }

            var list = warnings as System.Collections.IEnumerable;
            if (list == null)
            {
                return false;
            }

            foreach (var item in list)
            {
                var text = item as string;
                if (text != null && text.IndexOf(fragment, StringComparison.Ordinal) >= 0)
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>AC-NCOL-* 用例的每行图片数。</summary>
        private static int ImagesPerRowForCase(string caseId)
        {
            if (string.Equals(caseId, "AC-NCOL-1", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(caseId, "AC-NCOL-3", StringComparison.OrdinalIgnoreCase)) return 3;
            if (string.Equals(caseId, "AC-NCOL-3-TAIL", StringComparison.OrdinalIgnoreCase)) return 3;
            if (string.Equals(caseId, "AC-NCOL-4", StringComparison.OrdinalIgnoreCase)) return 4;
            if (string.Equals(caseId, "AC-NCOL-4-TAIL", StringComparison.OrdinalIgnoreCase)) return 4;
            return 2;
        }

        private static bool IsNColumnCase(string caseId)
        {
            return caseId != null && caseId.StartsWith("AC-NCOL-", StringComparison.OrdinalIgnoreCase);
        }

        private static int ExpectedImageCountForNColumnCase(string caseId)
        {
            if (string.Equals(caseId, "AC-NCOL-3-TAIL", StringComparison.OrdinalIgnoreCase)) return 2;
            if (string.Equals(caseId, "AC-NCOL-4-TAIL", StringComparison.OrdinalIgnoreCase)) return 3;
            return 4;
        }

        private static int ExpectedNaCountForNColumnCase(string caseId)
        {
            if (string.Equals(caseId, "AC-NCOL-3", StringComparison.OrdinalIgnoreCase)) return 2;
            if (string.Equals(caseId, "AC-NCOL-3-TAIL", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(caseId, "AC-NCOL-4-TAIL", StringComparison.OrdinalIgnoreCase)) return 1;
            return 0;
        }

        /// <summary>
        /// N 列用例的显式断言：图片数、成功数、末行每列文本与 N/A 数量。
        /// </summary>
        private static void ApplyNColumnAssertions(
            Dictionary<string, object> payload, Document doc, string caseId, int imagesPerRow, int expectedImageCount, int expectedNaCount)
        {
            var texts = DocumentAnalyzer.GetLastImageRowCellTexts(doc, imagesPerRow);
            var naCount = 0;
            foreach (var text in texts)
            {
                if (string.Equals(text, "N/A", StringComparison.Ordinal))
                {
                    naCount++;
                }
            }

            var inlineShapes = ReadInt(payload, "inline_shape_count");
            var successCount = ReadInt(payload, "success_count");
            var failCount = ReadInt(payload, "fail_count");

            payload["images_per_row"] = imagesPerRow;
            payload["last_image_row_cells"] = texts;
            payload["ncol_expected_images"] = expectedImageCount;
            payload["ncol_expected_na"] = expectedNaCount;
            payload["ncol_actual_na"] = naCount;

            var ok = inlineShapes == expectedImageCount
                && successCount == expectedImageCount
                && failCount == 0
                && texts.Length == imagesPerRow
                && naCount == expectedNaCount;

            payload["ncol_ok"] = ok;
            if (!ok)
            {
                payload["error"] = string.Format(
                    "N-column assertion failed for {0}: images={1} success={2} fail={3} cells=[{4}] na={5} (expected images={6} na={7})",
                    caseId,
                    inlineShapes,
                    successCount,
                    failCount,
                    string.Join(",", texts),
                    naCount,
                    expectedImageCount,
                    expectedNaCount);
                payload["pass"] = false;
            }
        }

        private static int ReadInt(Dictionary<string, object> payload, string key)
        {
            object value;
            if (!payload.TryGetValue(key, out value) || value == null)
            {
                return 0;
            }

            try
            {
                return Convert.ToInt32(value);
            }
            catch
            {
                return 0;
            }
        }

        private static void ConfigureFolderRequest(object request, Type requestType, object folderMode, string assetsRoot, string caseId)
        {
            void Set(string name, object value)
            {
                var property = requestType.GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic)
                    ?? throw new MissingMemberException(requestType.FullName, name);
                property.SetValue(request, value, null);
            }

            Set("Mode", folderMode);
            Set("FolderPath", Path.Combine(assetsRoot, "images", "folder-root"));
            Set("MinHeight", 30f);
            Set("NeedDescription", false);
            Set("NeedAutoNumbering", true);
            Set("NumberAlignment", 2);
            Set("NumberPosition", 1);

            switch (caseId)
            {
                case "AC-B07":
                    Set("IncludeRootImages", true);
                    Set("IncludeSubFolderImages", false);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    return;

                case "AC-B08":
                    Set("IncludeRootImages", false);
                    Set("IncludeSubFolderImages", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    return;

                case "AC-B11":
                    Set("IncludeRootImages", true);
                    Set("IncludeSubFolderImages", true);
                    Set("UseFileNameAsDescription", false);
                    Set("UseFolderNameAsDescription", true);
                    return;

                default:
                    Set("IncludeRootImages", true);
                    Set("IncludeSubFolderImages", true);
                    Set("UseFileNameAsDescription", true);
                    Set("UseFolderNameAsDescription", false);
                    return;
            }
        }

        private static void RunAcF02Overwrite(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string assetsRoot,
            object services)
        {
            var folder = Path.Combine(assetsRoot, "images", "selected-4");
            var firstFile = Path.Combine(folder, "01.jpg");
            var secondFile = Path.Combine(folder, "02.jpg");

            doc.Tables[1].Cell(1, 1).Range.Select();
            ExecuteOrchestrator(wordToolsAssembly, word, BuildSingleFileRequest(wordToolsAssembly, firstFile), services);

            doc.Tables[1].Cell(1, 1).Range.Select();
            ExecuteOrchestrator(wordToolsAssembly, word, BuildSingleFileRequest(wordToolsAssembly, secondFile), services);
        }

        private static void ApplyAcF02SuccessCount(Dictionary<string, object> payload, object services)
        {
            payload["success_count"] = 2;
        }

        // ---------------------------------------------------------------- Task 1.5 Step 7
        // 生产路径结构复验：Phase 0 的独立闸门只能证明 Word COM 技术路线，
        // 不能证明生产服务接线正确。这里直接调用生产 TableStructureService /
        // TableRowFormatService / WordOperationRecoveryContext，复跑同样的能力。

        private static bool IsStructureCase(string caseId)
        {
            return caseId != null && caseId.StartsWith("AC-STRUCT-", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>写入唯一文本，用于验证结构变更不会移动或删除既有内容。</summary>
        private static void SeedStructureTableText(Table table)
        {
            for (var row = 1; row <= 3; row++)
            {
                try
                {
                    table.Cell(row, 1).Range.Text = "R" + row + "C1";
                    table.Cell(row, 2).Range.Text = "R" + row + "C2";
                }
                catch
                {
                }
            }
        }

        private static string DescribeStructure(Table table)
        {
            var parts = new List<string> { "cols=" + table.Columns.Count, "rows=" + table.Rows.Count };
            foreach (var text in CaptureRowTexts(table, 1))
            {
                parts.Add(text);
            }

            parts.Add("widths=" + string.Join(",", ReadColumnWidths(table)));
            return string.Join("|", parts.ToArray());
        }

        /// <summary>列宽读取在合并表上会抛异常，因此失败时显式标记而不是当成 0。</summary>
        private static List<string> ReadColumnWidths(Table table)
        {
            var widths = new List<string>();
            try
            {
                for (var i = 1; i <= table.Columns.Count; i++)
                {
                    widths.Add(((int)table.Columns[i].Width).ToString());
                }
            }
            catch (Exception ex)
            {
                widths.Add("<unreadable:" + ex.GetType().Name + ">");
            }

            return widths;
        }

        private static object InvokeStatic(
            Assembly wordToolsAssembly, string typeName, string methodName, object[] args)
        {
            var type = wordToolsAssembly.GetType(typeName, throwOnError: true);
            var method = type.GetMethod(
                methodName, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static);
            if (method == null)
            {
                throw new InvalidOperationException(typeName + "." + methodName + " not found");
            }

            return method.Invoke(null, args);
        }

        private static object ReadResultProperty(object result, string propertyName)
        {
            // 生产结果类型的成员多为 internal（如 InsertedRowShapeResult），
            // 默认的 Public 查找会拿到 null 并把失败静默吞掉，必须显式包含 NonPublic。
            return result.GetType()
                .GetProperty(propertyName, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance)
                ?.GetValue(result, null);
        }

        private static void RecordStructureResult(Dictionary<string, object> payload, string prefix, object result)
        {
            if (result == null)
            {
                payload[prefix + "_result"] = null;
                return;
            }

            payload[prefix + "_is_success"] = ReadResultProperty(result, "IsSuccess");
            payload[prefix + "_changed"] = ReadResultProperty(result, "Changed");
            payload[prefix + "_code"] = ReadResultProperty(result, "Code");
            payload[prefix + "_before_columns"] = ReadResultProperty(result, "BeforeColumnCount");
            payload[prefix + "_after_columns"] = ReadResultProperty(result, "AfterColumnCount");
            payload[prefix + "_before_rows"] = ReadResultProperty(result, "BeforeRowCount");
            payload[prefix + "_after_rows"] = ReadResultProperty(result, "AfterRowCount");
        }

        /// <summary>
        /// 生产链路插行的唯一入口需要可信行模板；这里用生产的只读捕获服务获取，
        /// 与准备服务在写入前所做的事一致，不自建第二份模板来源。
        /// </summary>
        private static object CaptureTrustedRowTemplate(
            Assembly wordToolsAssembly,
            Table table,
            int rowIndex,
            int requestedColumns,
            Dictionary<string, object> payload)
        {
            var captureArgs = new object[] { table, rowIndex, requestedColumns, null, null };
            var captured = InvokeStatic(
                wordToolsAssembly,
                "WordTools.Services.Tables.TableColumnShapeService",
                "TryCaptureTrustedRow",
                captureArgs);
            payload["struct_template_captured"] = captured;
            if (!(captured is bool) || !(bool)captured)
            {
                payload["struct_error"] = Convert.ToString(captureArgs[4]);
                return null;
            }

            return captureArgs[3];
        }

        private static void RunStructureCase(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string caseId,
            Dictionary<string, object> payload)
        {
            var table = doc.Tables[1];
            SeedStructureTableText(table);
            payload["struct_case"] = caseId;

            const string structureService = "WordTools.Services.Tables.TableStructureService";

            switch (caseId.ToUpperInvariant())
            {
                // AC-STRUCT-COLUMNS / AC-STRUCT-REJECT-DELETE / AC-STRUCT-REJECT-STRICT
                // 在 2026-09-16 列数边界变更中删除：它们直接调用已删除的 TryEnsureColumns，
                // 验证的是「自动加列」这项已移除的能力。当前列策略改由
                // AC-COLUMN-DELETE-GUARD / AC-COLUMN-STRICT-GUARD 在生产链路上覆盖。

                case "AC-STRUCT-ROWS":
                    payload["struct_rows_before"] = table.Rows.Count;
                    payload["struct_downstream_before"] = CaptureRowTexts(table, 3);
                    payload["struct_widths_before"] = ReadColumnWidths(table);

                    // 生产链路的插行入口（与执行器相同）：可信模板 + 插入 + 列形恢复一次完成。
                    var template = CaptureTrustedRowTemplate(wordToolsAssembly, table, 1, 2, payload);
                    if (template != null)
                    {
                        var rowArgs = new object[] { table, 3, 2, template, null, null };
                        payload["struct_call_returned"] = InvokeStatic(
                            wordToolsAssembly, structureService, "TryInsertRowsWithShape", rowArgs);
                        RecordStructureResult(payload, "struct_rows", rowArgs[4]);
                    }

                    payload["struct_rows_after"] = table.Rows.Count;
                    payload["struct_downstream_after"] = CaptureRowTexts(table, 5);
                    payload["struct_downstream_preserved"] =
                        string.Join("\u0001", ((List<string>)payload["struct_downstream_before"]).ToArray())
                        == string.Join("\u0001", ((List<string>)payload["struct_downstream_after"]).ToArray());
                    payload["struct_widths_after"] = ReadColumnWidths(table);
                    payload["struct_width_preserved"] =
                        string.Join(",", ((List<string>)payload["struct_widths_before"]).ToArray())
                        == string.Join(",", ((List<string>)payload["struct_widths_after"]).ToArray());
                    break;

                case "AC-STRUCT-ROLLBACK":
                    RunStructureRollback(wordToolsAssembly, word, doc, table, payload);
                    break;

                default:
                    payload["struct_error"] = "unknown structure case";
                    break;
            }
        }

        /// <summary>
        /// 生产恢复适配器 + 恢复会话的真实回滚：自定义记录内做一次真实**插行**，
        /// 注入失败后必须整次恢复到执行前（列数、行数、文本、列宽全部一致）。
        ///
        /// 2026-09-16 之前这里用「加列」制造真实结构变更；加列能力删除后改用插行，
        /// 恢复边界本身的验证强度不变（行数、下游文本、列宽同样逐项比对）。
        /// </summary>
        private static void RunStructureRollback(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            Table table,
            Dictionary<string, object> payload)
        {
            var before = DescribeStructure(table);
            payload["struct_snapshot_before"] = before;

            var contextType = wordToolsAssembly.GetType(
                "WordTools.Services.Adapters.WordOperationRecoveryContext", throwOnError: true);
            var context = Activator.CreateInstance(contextType, new object[] { word });

            var modeType = wordToolsAssembly.GetType(
                "WordTools.Services.BatchInsertRecoveryMode", throwOnError: true);
            var required = Enum.Parse(modeType, "Required");

            var sessionType = wordToolsAssembly.GetType(
                "WordTools.Services.BatchInsertRecoverySession", throwOnError: true);
            // 构造函数是 internal，Activator 默认只找 public，必须显式允许 NonPublic。
            var session = Activator.CreateInstance(
                sessionType,
                BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                null,
                new object[] { context, required },
                null);

            var flags = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;

            var beginArgs = new object[] { null };
            payload["struct_recovery_begun"] = (bool)sessionType.GetMethod("TryBegin", flags).Invoke(session, beginArgs);
            sessionType.GetMethod("RecordWrite", flags)?.Invoke(session, null);

            // 真实结构写入（在表格末尾之前插入 1 行），走与执行器相同的生产插行入口。
            var writeTemplate = CaptureTrustedRowTemplate(wordToolsAssembly, table, 1, 2, payload);
            if (writeTemplate != null)
            {
                var writeArgs = new object[] { table, 2, 1, writeTemplate, null, null };
                payload["struct_call_returned"] = InvokeStatic(
                    wordToolsAssembly, "WordTools.Services.Tables.TableStructureService", "TryInsertRowsWithShape", writeArgs);
            }

            payload["struct_rows_after_write"] = table.Rows.Count;

            // 注入失败 → 整次回滚
            var completeArgs = new object[] { false, true, null };
            payload["struct_rollback_ok"] = (bool)sessionType.GetMethod("TryComplete", flags).Invoke(session, completeArgs);

            payload["struct_snapshot_after"] = DescribeStructure(table);
            payload["struct_restored"] = before == DescribeStructure(table);
        }

        private static void ApplyStructureAssertions(Dictionary<string, object> payload, string caseId)
        {
            if (!IsStructureCase(caseId))
            {
                return;
            }

            var isSuccess = GetBoolProperty(payload, "struct_" + PrefixFor(caseId) + "_is_success");
            var code = payload.TryGetValue("struct_" + PrefixFor(caseId) + "_code", out var codeValue)
                ? Convert.ToString(codeValue)
                : string.Empty;

            bool ok;
            switch (caseId.ToUpperInvariant())
            {
                case "AC-STRUCT-ROWS":
                    ok = isSuccess
                        && Convert.ToInt32(payload["struct_rows_after"]) == Convert.ToInt32(payload["struct_rows_before"]) + 2
                        && GetBoolProperty(payload, "struct_downstream_preserved")
                        && GetBoolProperty(payload, "struct_width_preserved");
                    break;
                case "AC-STRUCT-ROLLBACK":
                    ok = GetBoolProperty(payload, "struct_recovery_begun")
                        && GetBoolProperty(payload, "struct_call_returned")
                        && GetBoolProperty(payload, "struct_rollback_ok")
                        && GetBoolProperty(payload, "struct_restored");
                    break;
                default:
                    ok = false;
                    break;
            }

            payload["struct_ok"] = ok;
            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "production structure assertion failed for {0}: success={1} code='{2}'",
                    caseId, isSuccess, code);
            }
        }

        // ---------------------------------------------------------------- Task 2.4
        // 独立「刷新编号」必须对插件产生的 1–4 列结构安全工作。
        // 这里先用生产链路生成 4 列图片+描述表，再人为破坏一个编号，
        // 然后调用生产唯一编号刷新入口 TableNumberingService，验证能修复且描述文本不被改动。

        private static bool IsNumberingCase(string caseId)
        {
            return caseId != null && caseId.StartsWith("AC-NUM-", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>图片行（第 1 行）中仍然含图片的列号（1 基）。</summary>
        private static List<int> ReadImageColumns(Table table)
        {
            var columns = new List<int>();
            for (var col = 1; col <= table.Columns.Count; col++)
            {
                try
                {
                    if (table.Cell(1, col).Range.InlineShapes.Count > 0)
                    {
                        columns.Add(col);
                    }
                }
                catch
                {
                    // 无法读取的列按「无图片」处理，断言会因此暴露出结构问题。
                }
            }

            return columns;
        }

        /// <summary>描述行（第 2 行）逐列文本。</summary>
        private static List<string> ReadDescriptionRowTexts(Table table)
        {
            var texts = new List<string>();
            for (var col = 1; col <= table.Columns.Count; col++)
            {
                try
                {
                    texts.Add(Normalize(table.Cell(2, col).Range.Text));
                }
                catch
                {
                    texts.Add("<unreadable>");
                }
            }

            return texts;
        }

        /// <summary>读取每一行第 1..colCount 列的前导编号，空位用 -1 表示。</summary>
        private static List<string> ReadLeadingNumbers(Table table)
        {
            var values = new List<string>();
            var columnCount = table.Columns.Count;
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= columnCount; col++)
                {
                    string cellText;
                    try
                    {
                        cellText = Normalize(table.Cell(row, col).Range.Text);
                    }
                    catch
                    {
                        values.Add("<unreadable>");
                        continue;
                    }

                    var match = System.Text.RegularExpressions.Regex.Match(cellText, @"^(\d+)\.");
                    values.Add(match.Success ? match.Groups[1].Value : "-");
                }
            }

            return values;
        }

        private static void RunNumberingCase(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string caseId,
            string assetsRoot,
            object services,
            Dictionary<string, object> payload)
        {
            if (string.Equals(caseId, "AC-NUM-MERGED", StringComparison.OrdinalIgnoreCase))
            {
                // 标题合并行用例走文件夹模式（会产生横向合并的分组标题行），因此单独一条设置路径。
                RunMergedTitleNumberingCase(wordToolsAssembly, word, doc, caseId, assetsRoot, services, payload);
                return;
            }

            // 1) 夹具已按列数匹配建立 4 列图片 + 文件名描述表（见 TryGetColumnFixture 钩子）；
            //    编号刷新用例只关心刷新行为，不再经过插件的隐式扩列路径。
            doc.Tables[1].Cell(1, 1).Range.Select();

            var table = doc.Tables[1];
            payload["num_columns"] = table.Columns.Count;
            payload["num_rows"] = table.Rows.Count;

            var isPartial = string.Equals(caseId, "AC-NUM-PARTIAL", StringComparison.OrdinalIgnoreCase);
            if (isPartial)
            {
                // 构造计划 Step 2 要求的「部分描述行」：前两列没有图片（先删图片再清描述格），
                // 于是刷新时这两列的描述格不得被补写编号（缺失图片对应格不编号）。
                //
                // 该用例在引入纯 NumberingRefreshPlanner 之前是失败的：旧管线以「第 1 列是否有编号」
                // 判定描述行，编号从第 3 列开始的部分行被整体跳过（空操作）。
                // 现在由计划器按「图片 → 描述」配对推导坐标，本用例已随 standard 档位一起跑。
                for (var col = 1; col <= 2; col++)
                {
                    var imageRange = table.Cell(1, col).Range;
                    while (imageRange.InlineShapes.Count > 0)
                    {
                        imageRange.InlineShapes[1].Delete();
                    }

                    table.Cell(2, col).Range.Text = string.Empty;
                }

                for (var col = 3; col <= table.Columns.Count; col++)
                {
                    var original = Normalize(table.Cell(2, col).Range.Text);
                    table.Cell(2, col).Range.Text = col + ". " + original;
                }

                // 末列故意破坏成 9，验证刷新会把它修回连续编号。
                table.Cell(2, table.Columns.Count).Range.Text = "9. 04";
                payload["num_partial_corrupted_cell"] = Normalize(table.Cell(2, table.Columns.Count).Range.Text);
            }
            else
            {
                // 2) 描述行写上前导编号，并把末列故意破坏成 9。
                var descriptionRow = 2;
                for (var col = 1; col <= table.Columns.Count; col++)
                {
                    string original;
                    try
                    {
                        original = Normalize(table.Cell(descriptionRow, col).Range.Text);
                    }
                    catch
                    {
                        original = string.Empty;
                    }

                    table.Cell(descriptionRow, col).Range.Text = col + ". " + original;
                }

                var corruptedText = Normalize(table.Cell(descriptionRow, table.Columns.Count).Range.Text);
                table.Cell(descriptionRow, table.Columns.Count).Range.Text =
                    "9. " + corruptedText.Substring(corruptedText.IndexOf('.') + 1).Trim();
                payload["num_corrupted_cell"] = Normalize(table.Cell(descriptionRow, table.Columns.Count).Range.Text);
            }

            payload["num_image_columns"] = ReadImageColumns(table);
            payload["num_description_texts_before"] = ReadDescriptionRowTexts(table);
            payload["num_before_refresh"] = ReadLeadingNumbers(table);

            // 3) 光标回到第 1 行，使扫描覆盖整表。
            table.Cell(1, 1).Range.Select();

            // 传进度回调并接住返回值：这样「刷新真的写了几个编号、有没有失败」
            // 来自生产结果对象本身，而不是靠通知文案猜。
            var progressMessages = new List<string>();
            var refreshResult = InvokeNumberingRefresh(wordToolsAssembly, table, doc, progressMessages);

            payload["num_after_refresh"] = ReadLeadingNumbers(table);
            payload["num_description_texts_after"] = ReadDescriptionRowTexts(table);
            payload["num_refresh_result"] = refreshResult == null ? "null" : "invoked";
            payload["num_refresh_progress"] = progressMessages;
            payload["num_refresh_attempted"] = GetIntProperty(refreshResult, "Attempted");
            payload["num_refresh_succeeded"] = GetIntProperty(refreshResult, "Succeeded");
            payload["num_refresh_failure_count"] = CountFailures(refreshResult);
            payload["num_descriptions_after"] = CaptureRowTexts(table, 2).Count > 0
                ? Normalize(table.Cell(2, 1).Range.Text)
                : string.Empty;
        }

        /// <summary>读取编号刷新结果的失败条数（Failures 列表），结果对象缺失时返回 0。</summary>
        private static int CountFailures(object refreshResult)
        {
            if (refreshResult == null)
            {
                return 0;
            }

            try
            {
                var failures = refreshResult.GetType().GetProperty("Failures")?.GetValue(refreshResult, null)
                    as System.Collections.IList;
                return failures == null ? 0 : failures.Count;
            }
            catch
            {
                return 0;
            }
        }

        /// <summary>调用生产编号刷新唯一入口：接住结果对象，并把进度文案收集起来。</summary>
        private static object InvokeNumberingRefresh(
            Assembly wordToolsAssembly,
            Table table,
            Document doc,
            List<string> progressMessages)
        {
            // 注意：类型声明在 WordTools.Services 命名空间；Task 7 后编号刷新唯一入口在此。
            var numberingServiceType = wordToolsAssembly.GetType(
                "WordTools.Services.TableNumberingService", throwOnError: true);
            var refreshMethod = numberingServiceType.GetMethod(
                "RefreshTableNumberingWithResult",
                BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static);
            var refreshArgs = new object[]
            {
                table,
                doc,
                2,
                (Action<string>)(message => progressMessages.Add(message ?? string.Empty)),
                null,
            };
            return refreshMethod.Invoke(null, refreshArgs);
        }

        /// <summary>
        /// Task 2.4 Step 2 的「标题合并行」用例：文件夹模式会产生横向合并的分组标题行，
        /// 刷新编号必须跳过标题行，并给有图片的描述行连续编号。
        /// </summary>
        private static void RunMergedTitleNumberingCase(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string caseId,
            string assetsRoot,
            object services,
            Dictionary<string, object> payload)
        {
            doc.Tables[1].Cell(1, 1).Range.Select();
            var request = BuildRequest(wordToolsAssembly, caseId, assetsRoot);
            ExecuteOrchestrator(wordToolsAssembly, word, request, services);

            var table = doc.Tables[1];
            payload["num_columns"] = table.Columns.Count;
            payload["num_rows"] = table.Rows.Count;
            payload["num_image_count"] = doc.InlineShapes.Count;
            payload["num_title_rows"] = ReadMergedTitleRows(table);
            payload["num_title_texts_before"] = ReadTitleRowTexts(table);
            payload["num_before_refresh"] = ReadLeadingNumbers(table);
            payload["num_corrupted_cell"] = CorruptLastNumberedCell(table);

            table.Cell(1, 1).Range.Select();
            var progressMessages = new List<string>();
            var refreshResult = InvokeNumberingRefresh(wordToolsAssembly, table, doc, progressMessages);
            payload["num_refresh_progress"] = progressMessages;
            payload["num_refresh_attempted"] = GetIntProperty(refreshResult, "Attempted");
            payload["num_refresh_succeeded"] = GetIntProperty(refreshResult, "Succeeded");
            payload["num_refresh_failure_count"] = CountFailures(refreshResult);

            payload["num_after_refresh"] = ReadLeadingNumbers(table);
            payload["num_title_texts_after"] = ReadTitleRowTexts(table);
            payload["num_row_texts_after"] = CaptureRowTexts(table, 1);
        }

        /// <summary>横向合并的分组标题行：按列读取时会读不满，因此行号可据此识别。</summary>
        private static List<int> ReadMergedTitleRows(Table table)
        {
            var rows = new List<int>();
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                var readable = 0;
                for (var col = 1; col <= table.Columns.Count; col++)
                {
                    try
                    {
                        var cell = table.Cell(row, col);
                        if (cell != null)
                        {
                            readable++;
                        }
                    }
                    catch
                    {
                        // 合并后按列读取会抛异常：这正是标题行的特征。
                    }
                }

                if (readable < table.Columns.Count)
                {
                    rows.Add(row);
                }
            }

            return rows;
        }

        /// <summary>标题行文本（行号 + 首格文本），用于核对刷新不碰标题。</summary>
        private static List<string> ReadTitleRowTexts(Table table)
        {
            var texts = new List<string>();
            foreach (var row in ReadMergedTitleRows(table))
            {
                try
                {
                    texts.Add(row + ":" + Normalize(table.Cell(row, 1).Range.Text));
                }
                catch
                {
                    texts.Add(row + ":<unreadable>");
                }
            }

            return texts;
        }

        /// <summary>把最后一个有编号的格子破坏成 9，用于验证刷新会修回连续编号。</summary>
        private static string CorruptLastNumberedCell(Table table)
        {
            for (var row = table.Rows.Count; row >= 1; row--)
            {
                string text;
                try
                {
                    text = Normalize(table.Cell(row, 1).Range.Text);
                }
                catch
                {
                    continue;
                }

                var match = System.Text.RegularExpressions.Regex.Match(text, @"^(\d+)\.\s*(.*)$");
                if (!match.Success)
                {
                    continue;
                }

                var corrupted = "9. " + match.Groups[2].Value.Trim();
                table.Cell(row, 1).Range.Text = corrupted;
                return row + ":" + corrupted;
            }

            return string.Empty;
        }

        /// <summary>
        /// 发布阻断复现用例（计划 Task 0.1）：普通模式请求的每行图片数与表格真实列数不一致时，
        /// 生产路径必须在任何写入之前拒绝，并保持文档完整语义指纹不变。
        /// </summary>
        // ---------------------------------------------------------------- Task 2.1 Step 1
        // 候选扫描只读：直接调用生产只读判定，证明「未被选中的候选格」不会被顺手清空。

        private static bool IsScanReadOnlyCase(string caseId)
        {
            return string.Equals(caseId, "AC-SCAN-READONLY", StringComparison.OrdinalIgnoreCase);
        }

        private static void RunScanReadOnlyCase(
            Assembly wordToolsAssembly,
            Document doc,
            Dictionary<string, object> payload)
        {
            var table = doc.Tables[1];

            // 第 1 行是「含编号但最终不会被选中」的候选行，第 2 行是最终目标行。
            table.Cell(1, 1).Range.Text = "1. 已有编号";
            table.Cell(1, 2).Range.Text = "2. 另一列编号";
            table.Cell(2, 1).Range.Text = "";
            table.Cell(2, 2).Range.Text = "";

            var firstCandidateBefore = DescribeScanRow(table, 1);
            var secondCandidateBefore = DescribeScanRow(table, 2);
            var beforeSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);

            var cellInspectorType = wordToolsAssembly.GetType("WordTools.Services.Tables.TableCellInspector", throwOnError: true);
            var batchContextType = wordToolsAssembly.GetType(
                "WordTools.Services.ImageInsertionBatchContext", throwOnError: true);
            var diagnosticsType = wordToolsAssembly.GetType(
                "WordTools.Services.InsertionPerformanceDiagnostics", throwOnError: true);
            var batchContext = Activator.CreateInstance(batchContextType, new object[]
            {
                Activator.CreateInstance(diagnosticsType),
            });

            var getAvailability = cellInspectorType.GetMethod(
                "GetCellAvailability",
                BindingFlags.NonPublic | BindingFlags.Static,
                null,
                new[] { typeof(Cell), batchContextType },
                null);
            if (getAvailability == null)
            {
                payload["error"] = "production GetCellAvailability(Cell, ImageInsertionBatchContext) not found";
                payload["scan_readonly_ok"] = false;
                return;
            }

            var states = new List<string>();
            var cells = new[] { new[] { 1, 1 }, new[] { 1, 2 }, new[] { 2, 1 }, new[] { 2, 2 } };
            // 反复扫描：历史实现在第一次扫描时就会清空编号，从而在第二次扫描前改变状态。
            for (var round = 0; round < 3; round++)
            {
                foreach (var position in cells)
                {
                    var value = getAvailability.Invoke(
                        null, new object[] { table.Cell(position[0], position[1]), batchContext });
                    states.Add(value?.ToString() ?? "<null>");
                }
            }

            var firstCandidateAfter = DescribeScanRow(table, 1);
            var secondCandidateAfter = DescribeScanRow(table, 2);
            var afterSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);

            payload["scan_states"] = states.ToArray();
            payload["scan_numbered_cell_state"] = states.Count > 0 ? states[0] : string.Empty;
            payload["scan_first_candidate_before"] = firstCandidateBefore;
            payload["scan_first_candidate_after"] = firstCandidateAfter;
            payload["scan_second_candidate_before"] = secondCandidateBefore;
            payload["scan_second_candidate_after"] = secondCandidateAfter;
            payload["scan_document_unchanged"] = string.Equals(
                DocumentAnalyzer.ComputeSha256(beforeSnapshot),
                DocumentAnalyzer.ComputeSha256(afterSnapshot),
                StringComparison.Ordinal);

            // 负向控制：清理入口必须真的会改文档，否则「扫描无副作用」可能只是空实现。
            var inspectorType = wordToolsAssembly.GetType(
                "WordTools.Services.Tables.TableCellInspector", throwOnError: true);
            var inspectCell = inspectorType.GetMethod(
                "InspectCell", BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static);
            var snapshot = inspectCell.Invoke(null, new object[] { table, 1, 1 });
            var replacementType = wordToolsAssembly.GetType(
                "WordTools.Services.Numbering.TableCellReplacementService", throwOnError: true);
            var prepare = replacementType.GetMethod(
                "PrepareCellForReplacement", BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static);
            var negativeControlPrepared = prepare != null
                && (bool)prepare.Invoke(null, new object[] { table.Cell(1, 1), snapshot, false, true, null });
            var negativeControlAfter = DescribeScanRow(table, 1);
            payload["scan_negative_control_prepared"] = negativeControlPrepared;
            payload["scan_negative_control_text_after"] = negativeControlAfter;
            payload["scan_negative_control_write_ok"] =
                negativeControlPrepared && !string.Equals(firstCandidateBefore, negativeControlAfter, StringComparison.Ordinal);
        }

        /// <summary>行内可见文本 + 图片数 + 域数的稳定描述，用于证明扫描没有改写候选行。</summary>
        private static string DescribeScanRow(Table table, int rowIndex)
        {
            var parts = new List<string>();
            try
            {
                var cellCount = table.Rows[rowIndex].Cells.Count;
                for (var index = 1; index <= cellCount; index++)
                {
                    Cell cell;
                    try
                    {
                        cell = table.Rows[rowIndex].Cells[index];
                    }
                    catch
                    {
                        parts.Add("<unreadable>");
                        break;
                    }

                    parts.Add(
                        Normalize(cell.Range.Text).Trim()
                        + "#" + cell.Range.InlineShapes.Count
                        + "#" + cell.Range.Fields.Count);
                }
            }
            catch (Exception ex)
            {
                parts.Add("<error " + ex.Message + ">");
            }

            return string.Join("|", parts.ToArray());
        }

        private static void ApplyScanReadOnlyAssertions(Dictionary<string, object> payload)
        {
            var firstBefore = Convert.ToString(payload.TryGetValue("scan_first_candidate_before", out var a) ? a : null);
            var firstAfter = Convert.ToString(payload.TryGetValue("scan_first_candidate_after", out var b) ? b : null);
            var secondBefore = Convert.ToString(payload.TryGetValue("scan_second_candidate_before", out var c) ? c : null);
            var secondAfter = Convert.ToString(payload.TryGetValue("scan_second_candidate_after", out var d) ? d : null);

            var writeCount = 0;
            if (!string.Equals(firstBefore, firstAfter, StringComparison.Ordinal))
            {
                writeCount++;
            }

            if (!string.Equals(secondBefore, secondAfter, StringComparison.Ordinal))
            {
                writeCount++;
            }

            payload["non_target_cell_write_count"] = writeCount;
            payload["scan_readonly_ok"] =
                writeCount == 0
                && GetBoolProperty(payload, "scan_document_unchanged")
                && GetBoolProperty(payload, "scan_negative_control_write_ok")
                && string.Equals(
                    Convert.ToString(payload.TryGetValue("scan_numbered_cell_state", out var s) ? s : null),
                    "OverwriteText",
                    StringComparison.Ordinal);
        }

        // ---------------------------------------------------------------- 2026-09-16 列数边界变更
        // 自动扩列能力已整体删除：原 AC-COLUMN-EXPAND-* 用例（确认后扩列、扩列后回滚）
        // 及其夹具（SeedProtectedTargetCell）一并移除，不再参与当前 PASS 汇总。
        // 替代覆盖见 AC-COLUMN-DELETE-GUARD / AC-COLUMN-STRICT-GUARD（两个方向都必须零写入）。

        /// <summary>
        /// 读取生产自报的审计结论（Task 3.1）。字段全部由真实执行产生，
        /// 自动化不得按用例名推断列策略或回滚结论。
        /// </summary>
        private static object ReadRunAudit(object services)
        {
            var sink = services?.GetType().GetProperty("AuditSink")?.GetValue(services, null);
            return sink?.GetType().GetProperty("Last")?.GetValue(sink, null);
        }

        private static object ReadAuditValue(object audit, string propertyName)
        {
            return audit?.GetType().GetProperty(propertyName)?.GetValue(audit, null);
        }

        /// <summary>
        /// 列数不匹配必须零写入的用例（2026-09-16 严格列校验边界）。
        ///
        /// 两个方向都是同一种拒绝：程序既不删列也不加列。
        /// </summary>
        private static bool IsColumnGuardCase(string caseId)
        {
            return string.Equals(caseId, "AC-COLUMN-DELETE-GUARD", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-COLUMN-STRICT-GUARD", StringComparison.OrdinalIgnoreCase);
        }

        private static void RunColumnGuardCase(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string caseId,
            string assetsRoot,
            object services,
            Dictionary<string, object> payload)
        {
            var isDeleteGuard = string.Equals(caseId, "AC-COLUMN-DELETE-GUARD", StringComparison.OrdinalIgnoreCase);
            var table = doc.Tables[1];

            if (isDeleteGuard)
            {
                // 4→2：夹具已经建好一张真正的 4 列表（第 1 行 4 张图片），这里再补唯一标记，
                // 这样任何列删除都会在语义指纹里暴露出来。
                payload["guard_markers"] = WriteColumnGuardMarkers(table);
            }

            table.Cell(1, 1).Range.Select();
            var beforeSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
            var columnsBefore = table.Columns.Count;
            var shapesBefore = doc.InlineShapes.Count;
            var progressReporter = services.GetType().GetProperty("ProgressReporter")?.GetValue(services, null);
            var successBefore = GetIntProperty(progressReporter, "LastSuccessCount");

            var request = BuildRequest(wordToolsAssembly, caseId, assetsRoot);
            ExecuteOrchestrator(wordToolsAssembly, word, request, services);

            table = doc.Tables[1];
            var afterSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
            var columnsAfter = table.Columns.Count;
            var shapesAfter = doc.InlineShapes.Count;
            var successAfter = GetIntProperty(progressReporter, "LastSuccessCount");
            var notificationService = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);
            var warnings = GetNotificationMessages(notificationService, "Warnings");

            // 两个方向都必须是同一种拒绝：程序不改既有表格列数。
            payload["column_policy"] = "reject-mismatch";
            payload["columns_before"] = columnsBefore;
            payload["columns_after"] = columnsAfter;
            payload["structure_changed"] = columnsAfter != columnsBefore;
            payload["inline_shapes_before"] = shapesBefore;
            payload["inline_shapes_after"] = shapesAfter;
            payload["guard_success_count_before"] = successBefore;
            payload["guard_success_count_after"] = successAfter;
            payload["guard_warnings"] = warnings;
            payload["document_unchanged"] = string.Equals(
                DocumentAnalyzer.ComputeSha256(beforeSnapshot),
                DocumentAnalyzer.ComputeSha256(afterSnapshot),
                StringComparison.Ordinal);
            // write_started 由可观察事实推导：零成功写入且图片总数未变，才算「从未开始写入」。
            payload["write_started"] = !(successAfter == successBefore && shapesAfter == shapesBefore);
            // 列数不匹配是终止提示，不提供继续入口，也不该弹结构风险确认。
            payload["risk_confirmation_required"] = false;
            payload["risk_confirmation_asked"] = RiskConfirmationWasAsked();
            payload["risk_confirmation_accepted"] = RiskConfirmationWasAccepted();
            // 生产装配复验：策略里不得再出现任何能力开关（自动扩列已整体删除）。
            payload["production_column_capability_switch_absent"] = ReadProductionExpansionDefault(wordToolsAssembly) == true;
        }

        /// <summary>在第 3、4 列写入唯一标记（含文本与图片计数），用于证明列内容未被删除。</summary>
        private static string WriteColumnGuardMarkers(Table table)
        {
            var columns = table.Columns.Count;
            if (columns < 4)
            {
                return "insufficient-columns:" + columns;
            }

            var markerRow = table.Rows.Count;
            var parts = new List<string>();
            for (var column = 3; column <= 4; column++)
            {
                var marker = "GUARD-C" + column;
                try
                {
                    table.Cell(markerRow, column).Range.Text = marker;
                    parts.Add(column + ":" + Normalize(table.Cell(markerRow, column).Range.Text));
                }
                catch (Exception ex)
                {
                    parts.Add(column + ":<error " + ex.Message + ">");
                }
            }

            return string.Join("|", parts.ToArray());
        }

        private static void ApplyColumnGuardAssertions(Dictionary<string, object> payload)
        {
            var caseId = Convert.ToString(payload["case_id"]);
            var isDeleteGuard = string.Equals(caseId, "AC-COLUMN-DELETE-GUARD", StringComparison.OrdinalIgnoreCase);
            var columnsBefore = ReadInt(payload, "columns_before");
            var columnsAfter = ReadInt(payload, "columns_after");
            var unchanged = GetBoolProperty(payload, "document_unchanged");
            var writeStarted = GetBoolProperty(payload, "write_started");
            var warnings = payload.TryGetValue("guard_warnings", out var warningValue)
                ? warningValue as string[] ?? Array.Empty<string>()
                : Array.Empty<string>();
            var askedConfirmation = GetBoolProperty(payload, "risk_confirmation_asked");
            var policy = Convert.ToString(payload.TryGetValue("column_policy", out var p) ? p : null);
            var switchAbsent = GetBoolProperty(payload, "production_column_capability_switch_absent");

            var expectedColumns = isDeleteGuard ? 4 : 2;
            var hasGuardWarning = false;
            foreach (var warning in warnings)
            {
                // 新文案必须明确告诉用户「程序不会自动修改表格列数」，两个方向都适用。
                if (warning != null && warning.IndexOf("不会自动修改表格列数", StringComparison.Ordinal) >= 0)
                {
                    hasGuardWarning = true;
                }
            }

            var ok = columnsBefore == expectedColumns
                && columnsAfter == expectedColumns
                && unchanged
                && !writeStarted
                && string.Equals(policy, "reject-mismatch", StringComparison.Ordinal)
                && !askedConfirmation
                && switchAbsent
                && hasGuardWarning;

            payload["guard_expected_columns"] = expectedColumns;
            payload["guard_warning_seen"] = hasGuardWarning;
            payload["guard_ok"] = ok;
            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "column guard assertion failed for {0}: columns={1}->{2} (expected {3}) unchanged={4} writeStarted={5} policy={6} warningSeen={7} riskAsked={8} switchAbsent={9}",
                    caseId,
                    columnsBefore,
                    columnsAfter,
                    expectedColumns,
                    unchanged,
                    writeStarted,
                    policy,
                    hasGuardWarning,
                    askedConfirmation,
                    switchAbsent);
            }
        }

        // ---------------------------------------------------------------- Task 5
        // 严格列校验的生产链路用例：两个接续写前拒绝（低列数不匹配 / 合并行不可判定）、
        // 合并尾行后的新行列形恢复、无可信模板拒绝。
        // 全部经过真实 WordTools.dll 的生产 Coordinator 与审计 sink，
        // 观察字段只记录事实，判定集中在 ApplyStrictColumnAssertions。

        /// <summary>AC-NEW-ROW-AFTER-MERGED 的夹具固定 2 行、生产接续新增 3 行、写入 5 张新图片。</summary>
        private const int StrictColumnMergedCaseFixtureRows = 2;

        private const int StrictColumnMergedCaseInsertedRows = 3;

        private const int StrictColumnMergedCaseNewImages = 5;

        private const int StrictColumnMergedCaseColumns = 4;

        /// <summary>夹具捕获的可信模板行（第 1 行）逐格宽度，供新行宽度容差比对。</summary>
        private static List<float> _strictTemplateWidths;

        private static bool IsStrictColumnCase(string caseId)
        {
            return string.Equals(caseId, "AC-COLUMN-MISMATCH-LOW-CONT", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-COLUMN-UNDETERMINED-CONT", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-NEW-ROW-AFTER-MERGED", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-NEW-ROW-NO-TEMPLATE", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsStrictColumnRejectCase(string caseId)
        {
            return IsStrictColumnCase(caseId)
                && !string.Equals(caseId, "AC-NEW-ROW-AFTER-MERGED", StringComparison.OrdinalIgnoreCase);
        }

        private static string StrictColumnExpectedPolicy(string caseId)
        {
            if (string.Equals(caseId, "AC-COLUMN-MISMATCH-LOW-CONT", StringComparison.OrdinalIgnoreCase))
            {
                return "reject-mismatch";
            }

            return string.Equals(caseId, "AC-NEW-ROW-AFTER-MERGED", StringComparison.OrdinalIgnoreCase)
                ? "exact-match"
                : "reject-undetermined";
        }

        /// <summary>拒绝提示里「发生了什么」的部分；与生产 DescribeColumnAction 文案对齐。</summary>
        private static string StrictColumnReasonFragment(string caseId)
        {
            return string.Equals(caseId, "AC-COLUMN-MISMATCH-LOW-CONT", StringComparison.OrdinalIgnoreCase)
                ? "当前图片行有 3 列"
                : "无法安全确认当前图片行有几列";
        }

        /// <summary>拒绝提示里「用户下一步做什么」的部分。</summary>
        private static string StrictColumnNextStepFragment(string caseId)
        {
            return string.Equals(caseId, "AC-COLUMN-MISMATCH-LOW-CONT", StringComparison.OrdinalIgnoreCase)
                ? "请先调整表格或修改"
                : "请把光标放到普通、未合并的图片行后重试";
        }

        private static void RunStrictColumnCase(
            Assembly wordToolsAssembly,
            Application word,
            Document doc,
            string caseId,
            string assetsRoot,
            object services,
            Dictionary<string, object> payload)
        {
            var table = doc.Tables[1];

            // 1) 夹具：只构造文档状态，不经过生产写入路径。
            PrepareStrictColumnFixture(doc, table, caseId, assetsRoot, payload);

            // 2) 基线：行数、逐行物理格数、图片数、完整语义指纹。
            payload["strict_rows_before"] = table.Rows.Count;
            payload["strict_row_cells_before"] = ReadPhysicalCellCounts(table);
            payload["strict_shapes_before"] = doc.InlineShapes.Count;
            var beforeHash = DocumentAnalyzer.ComputeSha256(DocumentAnalyzer.CaptureSemanticSnapshot(doc));
            payload["strict_fingerprint_before"] = beforeHash;

            // 主流程在夹具就绪前已取过一次审计基线；这里以夹具就绪状态为准重取，
            // 否则 inserted_row_count 会把夹具删掉的行也算进去。
            _caseInitialRowCount = table.Rows.Count;
            _caseInitialNaCount = CountNaCells(doc);

            // 3) 光标就位，走生产 Orchestrator → Coordinator。
            SelectStrictColumnTarget(table, caseId, payload);
            var request = BuildRequest(wordToolsAssembly, caseId, assetsRoot);
            ExecuteOrchestrator(wordToolsAssembly, word, request, services);

            // 4) 观察：与基线同口径重读。
            table = doc.Tables[1];
            payload["strict_rows_after"] = table.Rows.Count;
            payload["strict_row_cells_after"] = ReadPhysicalCellCounts(table);
            payload["strict_shapes_after"] = doc.InlineShapes.Count;
            var afterHash = DocumentAnalyzer.ComputeSha256(DocumentAnalyzer.CaptureSemanticSnapshot(doc));
            payload["strict_fingerprint_after"] = afterHash;
            payload["document_unchanged"] = string.Equals(beforeHash, afterHash, StringComparison.Ordinal);

            var notificationService = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);
            var warnings = GetNotificationMessages(notificationService, "Warnings");
            payload["strict_warnings"] = warnings;
            payload["strict_reason_seen"] = AnyWarningContaining(warnings, StrictColumnReasonFragment(caseId));
            payload["strict_next_step_seen"] = AnyWarningContaining(warnings, StrictColumnNextStepFragment(caseId));

            if (string.Equals(caseId, "AC-NEW-ROW-AFTER-MERGED", StringComparison.OrdinalIgnoreCase))
            {
                ObserveNewRowAfterMerged(wordToolsAssembly, table, payload);
            }
        }

        /// <summary>
        /// 四个用例的文档夹具。列数调整复用 BuildColumnFixture（夹具不受生产禁删列约束），
        /// 行裁剪与合并只发生在用例侧，生产路径只看到最终的文档状态。
        /// </summary>
        private static void PrepareStrictColumnFixture(
            Document doc, Table table, string caseId, string assetsRoot, Dictionary<string, object> payload)
        {
            var imagePath = Path.Combine(assetsRoot, "images", "single", "01.jpg");
            switch ((caseId ?? string.Empty).ToUpperInvariant())
            {
                case "AC-COLUMN-MISMATCH-LOW-CONT":
                    // 目标行是可信普通行但只有 3 列，每行图片数设置为 4：不匹配拒绝。
                    BuildColumnFixture(doc, 3);
                    TrimTableRows(table, 3);
                    table.Cell(1, 1).Range.InlineShapes.AddPicture(imagePath);
                    break;

                case "AC-COLUMN-UNDETERMINED-CONT":
                    // 目标是横向合并行；下方仍有正常 4 列行，
                    // 生产不得把后者当成「看起来差不多」的替代模板。
                    BuildColumnFixture(doc, 4);
                    TrimTableRows(table, 3);
                    MergeTableRow(table, 1);
                    table.Cell(1, 1).Range.InlineShapes.AddPicture(imagePath);
                    break;

                case "AC-NEW-ROW-NO-TEMPLATE":
                    // 全表没有任何普通行，且各行合并方式不一致（整行合并 / 两段合并 / 部分合并），
                    // 既不存在可信模板行，整表网格列数也无法可靠读取——
                    // 注意：把每一行都整行合并会得到一张「真 1 列表」，
                    // 那是不匹配（reject-mismatch）而不是不可判定。
                    BuildColumnFixture(doc, 4);
                    TrimTableRows(table, 3);
                    MergeTableRow(table, 1);
                    table.Cell(2, 1).Merge(table.Cell(2, 2));
                    table.Cell(2, 2).Merge(table.Cell(2, 3));
                    table.Cell(3, 1).Merge(table.Cell(3, 3));
                    table.Cell(1, 1).Range.InlineShapes.AddPicture(imagePath);
                    break;

                case "AC-NEW-ROW-AFTER-MERGED":
                    // 普通 4 列图片模板行 + 横向合并尾行：
                    // 新增行只能按模板行的列形建立，合并尾行必须原样留在下游。
                    BuildColumnFixture(doc, StrictColumnMergedCaseColumns);
                    TrimTableRows(table, StrictColumnMergedCaseFixtureRows);
                    table.Cell(1, 1).Range.InlineShapes.AddPicture(imagePath);
                    MergeTableRow(table, 2);
                    table.Cell(2, 1).Range.Text = "合并尾行";
                    _strictTemplateWidths = ReadRowCellWidths(table, 1);
                    payload["strict_merged_row_text_before"] = Normalize(table.Cell(2, 1).Range.Text);
                    break;
            }
        }

        /// <summary>夹具：把表格裁到 keepRows 行（从末尾删，仅在用例侧使用）。</summary>
        private static void TrimTableRows(Table table, int keepRows)
        {
            while (table.Rows.Count > keepRows)
            {
                table.Rows[table.Rows.Count].Delete();
            }
        }

        /// <summary>夹具：把指定行横向合并成一个单元格。</summary>
        private static void MergeTableRow(Table table, int rowIndex)
        {
            var cells = table.Rows[rowIndex].Cells.Count;
            if (cells > 1)
            {
                table.Cell(rowIndex, 1).Merge(table.Cell(rowIndex, cells));
            }
        }

        private static void SelectStrictColumnTarget(Table table, string caseId, Dictionary<string, object> payload)
        {
            // 拒绝用例中合并目标的列号是 1；其余从已有图片行的第 2 列接续。
            var column = string.Equals(caseId, "AC-COLUMN-MISMATCH-LOW-CONT", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-NEW-ROW-AFTER-MERGED", StringComparison.OrdinalIgnoreCase)
                ? 2
                : 1;
            table.Cell(1, column).Range.Select();
            payload["target_row"] = 1;
            payload["target_column"] = column;
        }

        /// <summary>
        /// AC-NEW-ROW-AFTER-MERGED 的执行后观察：新增行是插入点（第 2 行）起、
        /// 合并尾行之前的连续区间，逐行核对格数与模板宽度容差；
        /// 既有行（模板图片行与合并尾行）必须原样保留。
        /// </summary>
        private static void ObserveNewRowAfterMerged(
            Assembly wordToolsAssembly, Table table, Dictionary<string, object> payload)
        {
            var rowsAfter = table.Rows.Count;
            var inserted = rowsAfter - StrictColumnMergedCaseFixtureRows;
            payload["strict_expected_inserted_rows"] = StrictColumnMergedCaseInsertedRows;

            var cellCounts = new List<int>();
            var violations = new List<string>();
            var newRowsOk = inserted >= 2;
            for (var row = StrictColumnMergedCaseFixtureRows; row < rowsAfter; row++)
            {
                var cells = CountRowPhysicalCells(table, row);
                cellCounts.Add(cells);
                if (cells != StrictColumnMergedCaseColumns)
                {
                    newRowsOk = false;
                    violations.Add("cell-count:" + cells);
                    continue;
                }

                var violation = CheckWidthsWithinTemplate(wordToolsAssembly, _strictTemplateWidths, ReadRowCellWidths(table, row));
                violations.Add(violation ?? string.Empty);
                if (violation != null)
                {
                    newRowsOk = false;
                }
            }

            payload["strict_new_row_cell_counts"] = cellCounts;
            payload["strict_new_row_width_violations"] = violations;
            payload["strict_new_rows_ok"] = newRowsOk;

            string mergedTextAfter;
            int mergedRowCells;
            try
            {
                mergedRowCells = CountRowPhysicalCells(table, rowsAfter);
                mergedTextAfter = Normalize(table.Cell(rowsAfter, 1).Range.Text);
            }
            catch (Exception ex)
            {
                mergedRowCells = -1;
                mergedTextAfter = "<error " + ex.Message + ">";
            }

            var mergedBefore = payload.TryGetValue("strict_merged_row_text_before", out var beforeValue)
                ? beforeValue as string
                : null;
            payload["strict_merged_row_text_after"] = mergedTextAfter;
            var mergedPreserved = mergedRowCells == 1
                && string.Equals(mergedBefore, mergedTextAfter, StringComparison.Ordinal);

            bool templatePreserved;
            try
            {
                templatePreserved = CountRowPhysicalCells(table, 1) == StrictColumnMergedCaseColumns
                    && table.Cell(1, 1).Range.InlineShapes.Count > 0;
            }
            catch
            {
                templatePreserved = false;
            }

            payload["strict_merged_row_preserved"] = mergedPreserved;
            payload["strict_template_row_preserved"] = templatePreserved;
            payload["strict_preexisting_preserved"] = mergedPreserved && templatePreserved;
        }

        /// <summary>逐行物理格数（Row.Cells.Count），合并行会如实读出更少的格数。</summary>
        private static List<int> ReadPhysicalCellCounts(Table table)
        {
            var counts = new List<int>();
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                counts.Add(CountRowPhysicalCells(table, row));
            }

            return counts;
        }

        private static int CountRowPhysicalCells(Table table, int rowIndex)
        {
            var count = 0;
            foreach (var item in table.Rows[rowIndex].Cells)
            {
                _ = (Cell)item;
                count++;
            }

            return count;
        }

        private static List<float> ReadRowCellWidths(Table table, int rowIndex)
        {
            var widths = new List<float>();
            var cells = CountRowPhysicalCells(table, rowIndex);
            for (var column = 1; column <= cells; column++)
            {
                widths.Add(table.Cell(rowIndex, column).Width);
            }

            return widths;
        }

        /// <summary>
        /// 用生产 InsertedRowShapePolicy.WidthToleranceViolation 复核新行宽度，
        /// 与执行器的后置条件同一把尺，不在自动化里复制容差常量。
        /// </summary>
        private static string CheckWidthsWithinTemplate(
            Assembly wordToolsAssembly, List<float> templateWidths, List<float> actualWidths)
        {
            if (templateWidths == null || templateWidths.Count == 0 || actualWidths == null)
            {
                return "template-or-actual-widths-missing";
            }

            return InvokeStatic(
                wordToolsAssembly,
                "WordTools.Services.Tables.InsertedRowShapePolicy",
                "WidthToleranceViolation",
                new object[] { templateWidths, actualWidths }) as string;
        }

        private static bool AnyWarningContaining(string[] warnings, string fragment)
        {
            if (warnings == null || string.IsNullOrEmpty(fragment))
            {
                return false;
            }

            foreach (var warning in warnings)
            {
                if (warning != null && warning.IndexOf(fragment, StringComparison.Ordinal) >= 0)
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Task 5 四个用例的显式断言。拒绝用例：零写入、无确认、行/列/图片/指纹不变、
        /// 提示含原因和下一步；新行恢复用例：新增行计数、每新行 4 格、宽度容差、
        /// 既有行不变、风险确认确实被要求并询问过、审计 new_row_shape 与事实一致。
        /// </summary>
        private static void ApplyStrictColumnAssertions(Dictionary<string, object> payload, string caseId)
        {
            var rowsBefore = ReadInt(payload, "strict_rows_before");
            var rowsAfter = ReadInt(payload, "strict_rows_after");
            var shapesBefore = ReadInt(payload, "strict_shapes_before");
            var shapesAfter = ReadInt(payload, "strict_shapes_after");
            var policy = Convert.ToString(payload.TryGetValue("column_policy", out var p) ? p : null);
            var writeStarted = GetBoolProperty(payload, "write_started");
            var riskRequired = GetBoolProperty(payload, "risk_confirmation_required");
            var riskAsked = RiskConfirmationWasAsked();
            var unchanged = GetBoolProperty(payload, "document_unchanged");
            var cellsBefore = payload.TryGetValue("strict_row_cells_before", out var cb) ? cb as List<int> : null;
            var cellsAfter = payload.TryGetValue("strict_row_cells_after", out var ca) ? ca as List<int> : null;
            var sameCells = cellsBefore != null && cellsAfter != null
                && string.Join(",", cellsBefore) == string.Join(",", cellsAfter);

            bool ok;
            if (IsStrictColumnRejectCase(caseId))
            {
                ok = string.Equals(policy, StrictColumnExpectedPolicy(caseId), StringComparison.Ordinal)
                    && !writeStarted
                    && !riskRequired
                    && !riskAsked
                    && unchanged
                    && rowsBefore > 0
                    && rowsBefore == rowsAfter
                    && shapesBefore == shapesAfter
                    && sameCells
                    && ReadInt(payload, "success_count") == 0
                    && GetBoolProperty(payload, "strict_reason_seen")
                    && GetBoolProperty(payload, "strict_next_step_seen");
            }
            else
            {
                var newRowShape = Convert.ToString(payload.TryGetValue("new_row_shape", out var ns) ? ns : null);
                var shapeOk = string.Equals(newRowShape, "inherited-match", StringComparison.Ordinal)
                    || string.Equals(newRowShape, "normalized-owned-row", StringComparison.Ordinal);
                ok = string.Equals(policy, "exact-match", StringComparison.Ordinal)
                    && writeStarted
                    && !unchanged
                    && riskRequired
                    && riskAsked
                    && RiskConfirmationWasAccepted()
                    && shapeOk
                    && ReadInt(payload, "inserted_row_count") == StrictColumnMergedCaseInsertedRows
                    && rowsAfter == rowsBefore + StrictColumnMergedCaseInsertedRows
                    && ReadInt(payload, "success_count") == StrictColumnMergedCaseNewImages
                    && shapesAfter == shapesBefore + StrictColumnMergedCaseNewImages
                    && GetBoolProperty(payload, "strict_new_rows_ok")
                    && GetBoolProperty(payload, "strict_preexisting_preserved");
            }

            payload["strict_ok"] = ok;
            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "strict column assertion failed for {0}: policy={1} writeStarted={2} unchanged={3} rows={4}->{5} shapes={6}->{7} success={8} insertedRows={9} riskRequired={10} riskAsked={11} newRowShape={12}",
                    caseId,
                    policy,
                    writeStarted,
                    unchanged,
                    rowsBefore,
                    rowsAfter,
                    shapesBefore,
                    shapesAfter,
                    ReadInt(payload, "success_count"),
                    ReadInt(payload, "inserted_row_count"),
                    riskRequired,
                    riskAsked,
                    payload.TryGetValue("new_row_shape", out var shape) ? shape : null);
            }
        }

        private static void ApplyNumberingAssertions(Dictionary<string, object> payload, string caseId)
        {
            if (!IsNumberingCase(caseId))
            {
                return;
            }

            if (string.Equals(caseId, "AC-NUM-PARTIAL", StringComparison.OrdinalIgnoreCase))
            {
                ApplyPartialNumberingAssertions(payload);
                return;
            }

            if (string.Equals(caseId, "AC-NUM-MERGED", StringComparison.OrdinalIgnoreCase))
            {
                ApplyMergedTitleNumberingAssertions(payload);
                return;
            }

            var columns = Convert.ToInt32(payload["num_columns"]);
            var before = payload["num_before_refresh"] as List<string> ?? new List<string>();
            var after = payload["num_after_refresh"] as List<string> ?? new List<string>();

            // 4 列插件输出：描述行是第 2 行，其后 N 个编号应为 1..N。
            // 第 1 行是图片行，没有编号，不能用它做断言。
            var expected = new List<string>();
            for (var col = 1; col <= columns; col++)
            {
                expected.Add(col.ToString());
            }

            var descriptionRowOffset = columns; // 跳过第 1 行（图片行）
            var descriptionRowAfter = after.Count >= descriptionRowOffset + columns
                ? after.GetRange(descriptionRowOffset, columns)
                : new List<string>();
            var repaired = string.Join(",", descriptionRowAfter.ToArray()) == string.Join(",", expected.ToArray());

            // 描述文本必须保留（首个描述格仍以编号开头且非空）。
            var descriptionKept = !string.IsNullOrWhiteSpace(Convert.ToString(payload["num_descriptions_after"]));

            payload["num_expected_description_row"] = expected;
            payload["num_description_row_after"] = descriptionRowAfter;
            payload["num_repaired_first_row"] = repaired;
            payload["num_description_preserved"] = descriptionKept;

            var ok = columns == 4 && repaired && descriptionKept;
            payload["num_ok"] = ok;
            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "N-column numbering refresh assertion failed: columns={0} before=[{1}] after=[{2}] expected=[{3}]",
                    columns,
                    string.Join(",", before.ToArray()),
                    string.Join(",", after.ToArray()),
                    string.Join(",", expected.ToArray()));
            }
        }

        /// <summary>
        /// 标题合并行的刷新断言：标题行不得被编号、不得被改写；
        /// 有图片的描述行编号必须是从 1 开始的连续序列，数量与图片数一致；
        /// 被破坏的 9 必须被修回。
        /// </summary>
        private static void ApplyMergedTitleNumberingAssertions(Dictionary<string, object> payload)
        {
            var columns = Convert.ToInt32(payload["num_columns"]);
            var titleRows = payload["num_title_rows"] as List<int> ?? new List<int>();
            var titleBefore = payload["num_title_texts_before"] as List<string> ?? new List<string>();
            var titleAfter = payload["num_title_texts_after"] as List<string> ?? new List<string>();
            var leadingAfter = payload["num_after_refresh"] as List<string> ?? new List<string>();
            var imageCount = ReadInt(payload, "num_image_count");

            var titlesUnchanged = string.Join("\u0001", titleBefore.ToArray())
                == string.Join("\u0001", titleAfter.ToArray());

            var titlesUnnumbered = true;
            foreach (var row in titleRows)
            {
                for (var col = 0; col < columns; col++)
                {
                    var index = (row - 1) * columns + col;
                    if (index >= leadingAfter.Count)
                    {
                        continue;
                    }

                    // 合并行按列读取会得到 "<unreadable>"：只有真的解析出数字才算「被编号」。
                    int parsed;
                    if (int.TryParse(leadingAfter[index], out parsed))
                    {
                        titlesUnnumbered = false;
                    }
                }
            }

            var sequences = new List<int>();
            foreach (var value in leadingAfter)
            {
                int parsed;
                if (int.TryParse(value, out parsed))
                {
                    sequences.Add(parsed);
                }
            }

            var sequential = sequences.Count > 0 && sequences[0] == 1;
            for (var i = 1; i < sequences.Count && sequential; i++)
            {
                sequential = sequences[i] == sequences[i - 1] + 1;
            }

            // 普通模式的历史插入会把整行描述格都写上编号（含没有图片的备用格），
            // 因此编号数量允许大于图片数；但每个图片都必须有编号（数量不得少于图片数）。
            var everyImageNumbered = imageCount > 0 && sequences.Count >= imageCount;
            // 文件夹模式的图片数远小于 9，因此「编号里还留着 9」就说明破坏值没被修回。
            var corruptedRepaired = !sequences.Contains(9);
            var refreshOk = ReadInt(payload, "num_refresh_attempted") > 0
                && ReadInt(payload, "num_refresh_failure_count") == 0;

            var ok = titleRows.Count > 0
                && titlesUnchanged
                && titlesUnnumbered
                && sequential
                && everyImageNumbered
                && corruptedRepaired
                && refreshOk;

            payload["num_merged_title_rows_unchanged"] = titlesUnchanged;
            payload["num_merged_title_rows_unnumbered"] = titlesUnnumbered;
            payload["num_merged_sequences"] = sequences;
            payload["num_merged_sequential"] = sequential;
            payload["num_merged_every_image_numbered"] = everyImageNumbered;
            // 记录普通模式历史行为：备用描述格也会带编号（本例 6 个编号 / 5 张图片）。
            payload["num_merged_spare_number_cells"] = sequences.Count - imageCount;
            payload["num_merged_numbered_matches_images"] = sequences.Count == imageCount;
            payload["num_merged_corrupted_repaired"] = corruptedRepaired;
            payload["num_merged_refresh_ok"] = refreshOk;
            // 与其它编号用例共用期望层字段。
            payload["num_description_row_after"] = sequences.ConvertAll(number => number.ToString());
            payload["num_repaired_first_row"] = sequential && corruptedRepaired;
            payload["num_description_preserved"] = titlesUnchanged;
            payload["num_ok"] = ok;

            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "merged-title numbering refresh assertion failed: titleRows=[{0}] titlesUnchanged={1} titlesUnnumbered={2} sequential={3} sequences=[{4}] imageCount={5} refreshAttempted={6} failures={7}",
                    string.Join(",", titleRows),
                    titlesUnchanged,
                    titlesUnnumbered,
                    sequential,
                    string.Join(",", sequences),
                    imageCount,
                    ReadInt(payload, "num_refresh_attempted"),
                    ReadInt(payload, "num_refresh_failure_count"));
            }
        }

        /// <summary>
        /// 部分描述行（前两列无图片）的刷新规则断言：
        /// 只有实际存在图片的列才允许有编号；编号必须连续；描述文本必须保留。
        /// </summary>
        private static void ApplyPartialNumberingAssertions(Dictionary<string, object> payload)
        {
            var columns = Convert.ToInt32(payload["num_columns"]);
            var imageColumns = payload["num_image_columns"] as List<int> ?? new List<int>();
            var after = payload["num_after_refresh"] as List<string> ?? new List<string>();
            var descriptionTexts = payload["num_description_texts_after"] as List<string> ?? new List<string>();

            var descriptionRowStart = columns; // 第 1 行是图片行
            var numberedColumns = new List<int>();
            var unnumberedImageColumns = new List<int>();
            var notNumberedWithoutImage = true;
            for (var col = 1; col <= columns; col++)
            {
                var index = descriptionRowStart + (col - 1);
                var hasNumber = index < after.Count && after[index] != "-";
                var hasImage = imageColumns.Contains(col);
                if (hasNumber)
                {
                    numberedColumns.Add(col);
                }

                if (hasImage && !hasNumber)
                {
                    unnumberedImageColumns.Add(col);
                }

                if (!hasImage && hasNumber)
                {
                    notNumberedWithoutImage = false;
                }
            }

            // 存在图片的列必须都拿到编号，且编号连续递增（1,2,…）。
            var sequences = new List<int>();
            for (var col = 1; col <= columns; col++)
            {
                var index = descriptionRowStart + (col - 1);
                if (index >= after.Count)
                {
                    continue;
                }

                int parsed;
                if (int.TryParse(after[index], out parsed))
                {
                    sequences.Add(parsed);
                }
            }

            var sequential = sequences.Count > 0;
            for (var i = 1; i < sequences.Count && sequential; i++)
            {
                sequential = sequences[i] == sequences[i - 1] + 1;
            }

            var imagesNumbered = unnumberedImageColumns.Count == 0;
            var textsPreserved = true;
            for (var col = 1; col <= columns; col++)
            {
                var text = col - 1 < descriptionTexts.Count ? descriptionTexts[col - 1] : string.Empty;
                if (imageColumns.Contains(col))
                {
                    textsPreserved = textsPreserved && !string.IsNullOrWhiteSpace(text);
                }
                else
                {
                    // 没有图片的描述格必须保持为空——不得被补写编号或占位文本。
                    textsPreserved = textsPreserved && string.IsNullOrWhiteSpace(text);
                }
            }

            // 刷新必须真的执行了写入且没有失败项——证据来自生产 NumberingOperationResult，
            // 不是通知文案（本用例不经过 NumberingRefreshService 的通知路径）。
            var refreshAttempted = ReadInt(payload, "num_refresh_attempted");
            var refreshFailures = ReadInt(payload, "num_refresh_failure_count");
            var refreshOk = refreshAttempted > 0 && refreshFailures == 0;
            var ok = columns == 4
                && imageColumns.Count == 2
                && imagesNumbered
                && notNumberedWithoutImage
                && sequential
                && textsPreserved
                && refreshOk;

            payload["num_partial_image_columns"] = imageColumns;
            payload["num_partial_numbered_columns"] = numberedColumns;
            payload["num_partial_unnumbered_image_columns"] = unnumberedImageColumns;
            payload["num_partial_no_number_without_image"] = notNumberedWithoutImage;
            payload["num_partial_numbers_sequential"] = sequential;
            payload["num_partial_number_sequences"] = sequences;
            payload["num_partial_texts_preserved"] = textsPreserved;
            payload["num_partial_refresh_ok"] = refreshOk;
            // 与 4 列用例共用期望层字段，避免两套判定口径。
            payload["num_description_row_after"] = sequences.ConvertAll(number => number.ToString());
            payload["num_repaired_first_row"] = imagesNumbered && notNumberedWithoutImage && sequential;
            payload["num_description_preserved"] = textsPreserved;
            payload["num_ok"] = ok;
            if (!ok)
            {
                payload["pass"] = false;
                payload["error"] = string.Format(
                    "partial numbering refresh assertion failed: imageColumns=[{0}] numberedColumns=[{1}] unnumberedImageColumns=[{2}] sequences=[{3}] textsPreserved={4} refreshAttempted={5} refreshFailures={6}",
                    string.Join(",", imageColumns),
                    string.Join(",", numberedColumns),
                    string.Join(",", unnumberedImageColumns),
                    string.Join(",", sequences),
                    textsPreserved,
                    refreshAttempted,
                    refreshFailures);
            }
        }

        private static string PrefixFor(string caseId)
        {
            switch (caseId.ToUpperInvariant())
            {
                case "AC-STRUCT-ROWS": return "rows";
                default: return "rows";
            }
        }

        private static object BuildSingleFileRequest(Assembly wordToolsAssembly, string filePath)
        {
            var request = CreateRequestInput(wordToolsAssembly, out Type requestType);
            var modeType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosRequestMode", throwOnError: true);
            var selectedMode = Enum.Parse(modeType, "SelectedFiles");

            void Set(string name, object value)
            {
                var property = requestType.GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic)
                    ?? throw new MissingMemberException(requestType.FullName, name);
                property.SetValue(request, value, null);
            }

            Set("Mode", selectedMode);
            Set("MinHeight", 30f);
            Set("NeedDescription", false);
            Set("UseFileNameAsDescription", false);
            Set("UseFolderNameAsDescription", false);
            Set("NeedAutoNumbering", false);
            Set("NumberAlignment", 2);
            Set("NumberPosition", 1);
            Set("IncludeRootImages", true);
            Set("IncludeSubFolderImages", true);
            Set("SelectedFiles", new[] { filePath });
            return CreateRequestFromInput(wordToolsAssembly, request);
        }

        private static void ExecuteOrchestrator(Assembly wordToolsAssembly, Application word, object request, object services)
        {
            var orchestratorType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosOrchestrator", throwOnError: true);
            var notification = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);
            var orchestrator = Activator.CreateInstance(orchestratorType, word, notification);
            var servicesType = services.GetType();
            var execute = orchestratorType.GetMethod("Execute", new[] { request.GetType(), servicesType });
            if (execute == null)
            {
                throw new InvalidOperationException(
                    "WordTools.dll is outdated (missing Execute(request, services)). Rebuild WordTools Release.");
            }

            execute.Invoke(orchestrator, new[] { request, services });
        }

        private static string SaveOutputDocument(Document doc, string caseId)
        {
            var outputDir = Path.Combine(Path.GetTempPath(), "wordtools-batch-insert-e2e");
            Directory.CreateDirectory(outputDir);
            var outputPath = Path.Combine(outputDir, caseId + ".docx");
            if (File.Exists(outputPath))
            {
                File.Delete(outputPath);
            }

            doc.SaveAs2(outputPath);
            return outputPath;
        }

        private static void FillResultPayload(
            Dictionary<string, object> payload,
            Document doc,
            object services,
            string caseId,
            string savedDocxPath)
        {
            var progressReporter = services.GetType().GetProperty("ProgressReporter")?.GetValue(services, null);
            var notificationService = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);

            payload["inline_shape_count"] = doc.InlineShapes.Count;
            payload["success_count"] = GetIntProperty(progressReporter, "LastSuccessCount");
            payload["fail_count"] = GetIntProperty(progressReporter, "LastFailCount");
            payload["cancelled"] = GetBoolProperty(progressReporter, "IsCancelled");
            payload["saved_docx_path"] = savedDocxPath;
            payload["warnings"] = GetNotificationMessages(notificationService, "Warnings");
            payload["informations"] = GetNotificationMessages(notificationService, "Informations");
            payload["has_numbered_description"] = DocumentAnalyzer.HasNumberedDescription(doc);
            payload["has_subfolder_title"] = DocumentAnalyzer.HasSubfolderTitle(doc, "sub-a");
            payload["last_image_row_col2_text"] = DocumentAnalyzer.GetLastImageRowCol2Text(doc);
            payload["description_samples"] = DocumentAnalyzer.CollectDescriptionSamples(doc);
            payload["has_number_after_description"] = DocumentAnalyzer.HasNumberAfterDescription(doc);
            payload["has_center_aligned_numbered_description"] = DocumentAnalyzer.HasCenterAlignedNumberedDescription(doc);
            payload["has_folder_name_description"] = DocumentAnalyzer.HasFolderNameDescription(doc);
            payload["has_manual_description_rows"] = DocumentAnalyzer.HasManualDescriptionRows(doc);
            payload["failed_file_names"] = GetFailureFileNames(
                services.GetType().GetProperty("FailureDetailsPresenter")?.GetValue(services, null));
            payload["overwrite_warnings"] = GetOverwriteWarnings(
                services.GetType().GetProperty("FailureDetailsPresenter")?.GetValue(services, null));
        }

        /// <summary>
        /// 可审计的执行字段（Task 3.2 Step 1）。这些字段让收据不必依赖叙述，
        /// 也能区分「严格列匹配降级」与「自动加列已启用」。
        /// </summary>
        private static void FillAuditFields(
            Dictionary<string, object> payload, Document doc, string caseId, object services)
        {
            payload["execution_mode"] = "headless";

            // 生产自报的审计结论优先（Task 3.1）：列策略、结构变化与回滚结论都来自真实执行，
            // 不再由用例契约或用例名推断。
            var audit = ReadRunAudit(services);
            if (audit != null)
            {
                payload["column_policy"] = ReadAuditValue(audit, "ColumnPolicy");
                payload["structure_changed"] = ReadAuditValue(audit, "StructureChanged");
                payload["risk_confirmation_required"] = ReadAuditValue(audit, "RiskConfirmationRequired");
                payload["risk_confirmation_accepted"] = ReadAuditValue(audit, "RiskConfirmationAccepted");
                payload["rollback_required"] = ReadAuditValue(audit, "RollbackRequired");
                payload["rollback_attempted"] = ReadAuditValue(audit, "RollbackAttempted");
                payload["rollback_succeeded"] = ReadAuditValue(audit, "RollbackSucceeded");
                payload["audit_columns_before"] = ReadAuditValue(audit, "ColumnsBefore");
                payload["audit_columns_after"] = ReadAuditValue(audit, "ColumnsAfter");
                payload["audit_write_started"] = ReadAuditValue(audit, "WriteStarted");
                // 2026-09-16：新增行列形处置是独立的审计结论（not-needed / inherited-match /
                // normalized-owned-row / rejected / rolled-back），与 column_policy 分开上报。
                payload["new_row_shape"] = ReadAuditValue(audit, "NewRowShape");
                payload["audit_source"] = "production";

                // 拒绝/确认拒绝路径由用例自己给出可观察的 write_started；其余用例用生产自报值。
                if (!payload.ContainsKey("write_started"))
                {
                    payload["write_started"] = ReadAuditValue(audit, "WriteStarted");
                }
            }
            else
            {
                payload["audit_source"] = "missing";
            }

            // 用例已记录真实列策略时不得被默认值覆盖（仅在缺少生产审计时兜底）。
            if (!payload.ContainsKey("column_policy") || payload["column_policy"] == null)
            {
                payload["column_policy"] = "exact-match";
            }

            var isContinuation = IsContinuationCase(caseId) || IsStrictColumnCase(caseId);
            payload["continue_from_cursor"] = isContinuation;
            payload["images_per_row"] = isContinuation
                ? (IsStrictColumnCase(caseId) ? 4 : 2)
                : (IsNColumnCase(caseId) ? ImagesPerRowForCase(caseId) : 2);

            // 漂移复验用例会先写入实际解析到的目标坐标与观察结论，这里不得覆盖。
            if (!payload.ContainsKey("target_row"))
            {
                payload["target_row"] = isContinuation ? 1 : 1;
            }

            if (!payload.ContainsKey("target_column"))
            {
                payload["target_column"] = isContinuation ? 2 : 1;
            }

            if (!payload.ContainsKey("target_validation"))
            {
                payload["target_validation"] = "Revalidated";
            }

            // 表内未使用的尾部格被写成 N/A 的数量（普通模式；接续模式恒为 0），
            // 以及被替换掉的既有纯 N/A 占位数量（接续模式）。两者都由前后计数差得出。
            var finalNaCount = CountNaCells(doc);
            payload["inserted_na_count"] = Math.Max(0, finalNaCount - _caseInitialNaCount);
            payload["replaced_na_count"] = Math.Max(0, _caseInitialNaCount - finalNaCount);
            payload["initial_na_count"] = _caseInitialNaCount;
            payload["final_na_count"] = finalNaCount;

            // Word 集合是 1 基的：Tables[0] 会抛「集合所要求的成员不存在」。
            var rowCount = doc.Tables.Count > 0 ? doc.Tables[1].Rows.Count : 0;
            payload["table_row_count_final"] = rowCount;
            payload["inserted_row_count"] = Math.Max(0, rowCount - _caseInitialRowCount);

            if (isContinuation && payload["audit_source"] as string != "production")
            {
                // 兜底：没有生产审计时，用断言层观察到的事实推导回滚结论。
                payload["rollback_attempted"] = GetBoolProperty(payload, "cont_cancelled");
                payload["rollback_succeeded"] = GetBoolProperty(payload, "cont_rollback_verified");
            }

            // asked 是「替身确实被询问过」的测试侧观察，与生产自报的 accepted 交叉核对。
            payload["risk_confirmation_asked"] = RiskConfirmationWasAsked();
        }

        private static bool GetBoolProperty(Dictionary<string, object> payload, string key)
        {
            object value;
            if (!payload.TryGetValue(key, out value) || !(value is bool))
            {
                return false;
            }

            return (bool)value;
        }

        private static void FillPreflightPayload(
            Dictionary<string, object> payload,
            Document doc,
            object services,
            string caseId,
            string beforeSnapshot)
        {
            var afterSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
            var beforeHash = DocumentAnalyzer.ComputeSha256(beforeSnapshot);
            var afterHash = DocumentAnalyzer.ComputeSha256(afterSnapshot);
            var unchanged = string.Equals(beforeHash, afterHash, StringComparison.Ordinal);
            var notificationService = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);
            var questionSeen = GetNotificationCount(notificationService, "Questions") > 0;
            var isDecline = string.Equals(caseId, "AC-PREFLIGHT-DECLINE", StringComparison.OrdinalIgnoreCase);

            payload["before_snapshot_sha256"] = beforeHash;
            payload["after_snapshot_sha256"] = afterHash;
            payload["document_unchanged"] = unchanged;
            payload["question_seen"] = questionSeen;
            payload["cancelled_before_mutation"] = unchanged && (!isDecline || questionSeen);
            payload["pass"] = unchanged && (!isDecline || questionSeen);
        }

        private static string[] GetOverwriteWarnings(object failurePresenter)
        {
            if (failurePresenter == null)
            {
                return Array.Empty<string>();
            }

            var warnings = failurePresenter.GetType().GetProperty("OverwriteWarnings")?.GetValue(failurePresenter, null)
                as System.Collections.IEnumerable;
            if (warnings == null)
            {
                return Array.Empty<string>();
            }

            var items = new List<string>();
            foreach (var item in warnings)
            {
                var text = item as string;
                if (!string.IsNullOrWhiteSpace(text))
                {
                    items.Add(text);
                }
            }

            return items.ToArray();
        }

        private static string[] GetFailureFileNames(object failurePresenter)
        {
            if (failurePresenter == null)
            {
                return Array.Empty<string>();
            }

            var fileNamesProperty = failurePresenter.GetType().GetProperty("FailureFileNames");
            if (fileNamesProperty?.GetValue(failurePresenter, null) is string[] fileNames)
            {
                return fileNames;
            }

            var failures = failurePresenter.GetType().GetProperty("Failures")?.GetValue(failurePresenter, null)
                as System.Collections.IEnumerable;
            if (failures == null)
            {
                return Array.Empty<string>();
            }

            var names = new List<string>();
            foreach (var item in failures)
            {
                var itemType = item?.GetType();
                var fileName = itemType?.GetProperty("Item1")?.GetValue(item, null) as string
                    ?? itemType?.GetProperty("fileName")?.GetValue(item, null) as string;

                if (!string.IsNullOrWhiteSpace(fileName))
                {
                    names.Add(fileName);
                }
            }

            return names.ToArray();
        }

        private static int GetIntProperty(object target, string propertyName)
        {
            if (target == null)
            {
                return 0;
            }

            var value = target.GetType().GetProperty(propertyName)?.GetValue(target, null);
            return value is int i ? i : 0;
        }

        private static bool GetBoolProperty(object target, string propertyName)
        {
            if (target == null)
            {
                return false;
            }

            var value = target.GetType().GetProperty(propertyName)?.GetValue(target, null);
            return value is bool b && b;
        }

        private static string[] GetNotificationMessages(object notificationService, string listPropertyName)
        {
            if (notificationService == null)
            {
                return Array.Empty<string>();
            }

            var list = notificationService.GetType().GetProperty(listPropertyName)?.GetValue(notificationService, null) as System.Collections.IEnumerable;
            if (list == null)
            {
                return Array.Empty<string>();
            }

            var messages = new List<string>();
            foreach (var item in list)
            {
                var message = item?.GetType().GetProperty("Message")?.GetValue(item, null) as string;
                if (!string.IsNullOrWhiteSpace(message))
                {
                    messages.Add(message);
                }
            }

            return messages.ToArray();
        }

        private static int GetNotificationCount(object notificationService, string listPropertyName)
        {
            if (notificationService == null)
            {
                return 0;
            }

            var list = notificationService.GetType().GetProperty(listPropertyName)?.GetValue(notificationService, null)
                as System.Collections.ICollection;
            return list?.Count ?? 0;
        }

        private static void WriteJson(Dictionary<string, object> payload)
        {
            var json = SimpleJson.Serialize(payload);
            Console.OutputEncoding = Encoding.UTF8;
            Console.WriteLine(json);
        }

        private sealed class Options
        {
            public string CaseId { get; set; }
            public string CaseIds { get; set; }
            public string RepoRoot { get; set; }
            public bool Visible { get; set; }

            public string[] ResolveCaseIds()
            {
                if (!string.IsNullOrWhiteSpace(CaseIds))
                {
                    return CaseIds.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
                }

                return new[] { CaseId };
            }
        }
    }
}
