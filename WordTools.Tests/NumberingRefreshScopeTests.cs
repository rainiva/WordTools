using System.Reflection;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using Xunit;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Tests
{
    public class NumberingRefreshScopeTests
    {
        [Fact]
        public void Dialog_defaults_to_cursor_each_time_and_exposes_explicit_whole_table_choice()
        {
            RunSta(() =>
            {
                using (var dialog = CreateDialog(17))
                {
                    var cursor = Assert.IsType<RadioButton>(dialog.Controls.Find("radFromCursor", true).Single());
                    var whole = Assert.IsType<RadioButton>(dialog.Controls.Find("radWholeTable", true).Single());
                    Assert.True(cursor.Checked);
                    Assert.False(whole.Checked);
                    Assert.Equal(17, SelectedStart(dialog));
                    whole.Checked = true;
                    Assert.False(cursor.Checked);
                    Assert.Equal(1, SelectedStart(dialog));
                    Assert.Equal(DialogResult.Cancel, ((Button)dialog.CancelButton).DialogResult);
                    Assert.Equal("开始刷新", ((Button)dialog.AcceptButton).Text);
                }
                using (var reopened = CreateDialog(17)) Assert.Equal(17, SelectedStart(reopened));
            });
        }

        private static Form CreateDialog(int start)
        {
            var type = typeof(NumberingRefreshService).Assembly.GetType("WordTools.Forms.NumberingRefreshScopeDialog");
            Assert.NotNull(type);
            return (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                null, new object[] { start }, null);
        }

        private static int SelectedStart(Form dialog) => (int)dialog.GetType()
            .GetProperty("SelectedStartRow", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(dialog);

        [Theory]
        [InlineData("cancel", DialogResult.Cancel)]
        [InlineData("close", DialogResult.Cancel)]
        [InlineData("escape", DialogResult.Cancel)]
        [InlineData("enter", DialogResult.OK)]
        public void Dialog_keyboard_and_close_actions_use_the_expected_result(string action, DialogResult expected)
        {
            RunSta(() =>
            {
                using var dialog = CreateDialog(17);
                dialog.StartPosition = FormStartPosition.Manual;
                dialog.Location = new System.Drawing.Point(-20000, -20000);
                dialog.Shown += (_, _) => dialog.BeginInvoke((Action)(() =>
                {
                    if (action == "close") dialog.Close();
                    else if (action == "cancel") ((Button)dialog.CancelButton).PerformClick();
                    else typeof(Form).GetMethod("ProcessDialogKey", BindingFlags.Instance | BindingFlags.NonPublic)
                        .Invoke(dialog, new object[] { action == "escape" ? Keys.Escape : Keys.Enter });
                }));
                Assert.Equal(expected, dialog.ShowDialog());
                Assert.Equal(17, SelectedStart(dialog));
            });
        }

        [Theory]
        [InlineData(1f)]
        [InlineData(1.5f)]
        public void Dialog_text_and_buttons_fit_at_normal_and_larger_font_sizes(float scale)
        {
            RunSta(() =>
            {
                using var dialog = CreateDialog(12345);
                using var font = new System.Drawing.Font(dialog.Font.FontFamily, dialog.Font.Size * scale);
                dialog.Font = font;
                dialog.StartPosition = FormStartPosition.Manual;
                dialog.Location = new System.Drawing.Point(-20000, -20000);
                dialog.Show();
                System.Windows.Forms.Application.DoEvents();
                dialog.PerformLayout();
                var controls = Descendants(dialog).ToArray();
                Assert.All(controls.OfType<Label>(), label => Assert.True(label.Height >= label.PreferredHeight));
                Assert.All(controls.Where(control => control.Parent != null), control =>
                    Assert.True(control.Right <= control.Parent.ClientSize.Width && control.Bottom <= control.Parent.ClientSize.Height,
                        "Clipped control: " + control.Name + " " + control.Text + " " + control.Bounds + " parent=" + control.Parent.ClientSize));
                if (Environment.GetEnvironmentVariable("WORDTOOLS_CAPTURE_SCOPE_UI") == "1")
                {
                    using var bitmap = new System.Drawing.Bitmap(dialog.Width, dialog.Height);
                    dialog.DrawToBitmap(bitmap, new System.Drawing.Rectangle(0, 0, bitmap.Width, bitmap.Height));
                    string path = Path.Combine(AppContext.BaseDirectory, "numbering-scope-" + (int)(scale * 100) + "-" + Guid.NewGuid().ToString("N") + ".png");
                    Assert.False(File.Exists(path));
                    bitmap.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                }
            });
        }

        private static IEnumerable<Control> Descendants(Control parent)
        {
            foreach (Control child in parent.Controls)
            {
                yield return child;
                foreach (var descendant in Descendants(child)) yield return descendant;
            }
        }

        private static void RunSta(Action action)
        {
            Exception failure = null;
            var thread = new Thread(() => { try { action(); } catch (Exception ex) { failure = ex; } });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            Assert.True(thread.Join(TimeSpan.FromSeconds(15)), "Dialog test timed out");
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Chosen_scope_controls_whether_a_blank_caption_before_the_cursor_is_repaired(bool wholeTable)
        {
            var fixture = new RefreshFixture();
            var service = CreateService(fixture, start =>
            {
                Assert.Equal(3, start);
                Assert.Equal(0, fixture.UndoStarts);
                Assert.Empty(fixture.WrittenRows);
                // A modal dialog can pump messages; the original cursor boundary must remain captured.
                fixture.CursorRow = 2;
                return wholeTable ? 1 : start;
            });

            service.RefreshFromCurrentSelection();

            Assert.Empty(fixture.Errors);
            Assert.Equal(wholeTable ? new[] { 2, 4 } : new[] { 4 }, fixture.WrittenRows);
            Assert.Equal(wholeTable ? "1." : "", fixture.Text[2]);
            Assert.Equal("2.", fixture.Text[4]);
            Assert.Equal(1, fixture.UndoStarts);
            Assert.Equal(1, fixture.UndoEnds);
        }

        [Fact]
        public void Cancelling_scope_selection_does_not_start_undo_or_write()
        {
            var fixture = new RefreshFixture();
            CreateService(fixture, _ => null).RefreshFromCurrentSelection();
            Assert.Empty(fixture.WrittenRows);
            Assert.Empty(fixture.Errors);
            Assert.Equal(0, fixture.UndoStarts);
            Assert.Equal(0, fixture.UiPumps);
        }

        [Fact]
        public void Document_switch_during_scope_selection_stops_before_undo_or_writes()
        {
            var fixture = new RefreshFixture();
            CreateService(fixture, _ =>
            {
                fixture.ActiveDocument = null;
                return 1;
            }).RefreshFromCurrentSelection();
            Assert.Empty(fixture.WrittenRows);
            Assert.Equal(0, fixture.UndoStarts);
            Assert.Contains(fixture.Warnings, text => text.Contains("活动文档已改变"));
        }

        [Fact]
        public void Existing_noninteractive_entry_preserves_cursor_scope()
        {
            var fixture = new RefreshFixture();
            new NumberingRefreshService(fixture, fixture).RefreshFromCurrentSelection();
            Assert.Empty(fixture.Errors);
            Assert.Equal(new[] { 4 }, fixture.WrittenRows);
            Assert.Equal("", fixture.Text[2]);
        }

        private static NumberingRefreshService CreateService(RefreshFixture fixture, Func<int, int?> chooseStart)
        {
            return new NumberingRefreshService(fixture, fixture, chooseStart);
        }

        // COM calls are replaced at the Office interface boundary; reader, planner, writer and undo
        // orchestration remain production code so this reproduces a blank caption above the cursor.
        private sealed class RefreshFixture : IWordApplicationContext, INotificationService
        {
            internal readonly Dictionary<int, string> Text = new() { [1] = "", [2] = "", [3] = "", [4] = "" };
            internal readonly List<int> WrittenRows = new();
            internal readonly List<string> Errors = new();
            internal readonly List<string> Warnings = new();
            internal int CursorRow = 4;
            internal int UndoStarts, UndoEnds, UiPumps;
            private bool _recording;
            private string _recordName;
            internal Word.Document ActiveDocument;
            private readonly Word.Table _table;
            public Word.Application Application { get; }
            public bool ScreenUpdating { get; set; } = true;

            internal RefreshFixture()
            {
                ActiveDocument = Proxy<Word.Document>((method, _) => method.Name switch
                {
                    "get_ActiveWindow" => Proxy<Word.Window>((_, _) => Proxy<Word.View>((_, _) => false)),
                    _ => throw Unexpected(method)
                });
                _table = Proxy<Word.Table>((method, args) => method.Name switch
                {
                    "Cell" => CellAt((int)args[0]),
                    "get_Rows" => Proxy<Word.Rows>((_, _) => 4),
                    "get_Columns" => Proxy<Word.Columns>((_, _) => 1),
                    "get_Range" => RangeAt(1),
                    _ => throw Unexpected(method)
                });
                var selection = Proxy<Word.Selection>((method, _) => method.Name switch
                {
                    "get_Information" => true,
                    "get_Tables" => Proxy<Word.Tables>((_, _) => _table),
                    "get_Range" => RangeAt(CursorRow),
                    _ => throw Unexpected(method)
                });
                var undo = Proxy<Word.UndoRecord>((method, args) => method.Name switch
                {
                    "get_IsRecordingCustomRecord" => _recording,
                    "get_CustomRecordLevel" => 1,
                    "get_CustomRecordName" => _recordName,
                    "StartCustomRecord" => StartUndo((string)args[0]),
                    "EndCustomRecord" => EndUndo(),
                    _ => throw Unexpected(method)
                });
                Application = Proxy<Word.Application>((method, args) => method.Name switch
                {
                    "get_ActiveDocument" => ActiveDocument,
                    "get_Selection" => selection,
                    "get_UndoRecord" => undo,
                    "get_ScreenUpdating" => ScreenUpdating,
                    "set_ScreenUpdating" => SetScreenUpdating((bool)args[0]),
                    _ => throw Unexpected(method)
                });
            }

            private Word.Cell CellAt(int row) => Proxy<Word.Cell>((method, _) => method.Name switch
            {
                "get_RowIndex" => row,
                "get_Range" => RangeAt(row),
                _ => throw Unexpected(method)
            });

            private Word.Range RangeAt(int row) => Proxy<Word.Range>((method, args) => method.Name switch
            {
                "get_Start" => row * 10,
                "get_End" => row * 10 + 5,
                "SetRange" => null,
                "get_Text" => Text[row],
                "set_Text" => WriteText(row, (string)args[0]),
                "get_Document" => ActiveDocument,
                "get_Application" => Application,
                "get_Cells" => Proxy<Word.Cells>((_, _) => CellAt(row)),
                "get_InlineShapes" => Proxy<Word.InlineShapes>((_, _) => row % 2),
                "get_ListFormat" => Proxy<Word.ListFormat>((_, _) => WdListType.wdListNoNumbering),
                "get_Fields" => Proxy<Word.Fields>((member, _) => member.Name == "get_Count" ? 0 : Array.Empty<Word.Field>().GetEnumerator()),
                "get_ParagraphFormat" => Proxy<Word.ParagraphFormat>((_, _) => null),
                _ => throw Unexpected(method)
            });

            private object WriteText(int row, string text) { Text[row] = text; WrittenRows.Add(row); return null; }
            private object StartUndo(string name) { _recordName = name; _recording = true; UndoStarts++; return null; }
            private object EndUndo() { _recording = false; UndoEnds++; return null; }
            private object SetScreenUpdating(bool enabled) { ScreenUpdating = enabled; return null; }
            public void SetStatusBar(string text) { }
            public void DoEvents() => UiPumps++;
            public void ShowInformation(string message, string title) { }
            public void ShowWarning(string message, string title) => Warnings.Add(message);
            public void ShowError(string message, string title) => Errors.Add(message);
            public DialogResult ShowQuestion(string message, string title, MessageBoxButtons buttons, MessageBoxIcon icon)
                => throw new InvalidOperationException("Scope choice must not add another confirmation");
        }

        private static Exception Unexpected(MethodInfo method) => new InvalidOperationException(method.Name);
        private static T Proxy<T>(Func<MethodInfo, object[], object> invoke) where T : class
        {
            var proxy = DispatchProxy.Create<T, OfficeProxy>();
            ((OfficeProxy)(object)proxy).Handler = invoke;
            return proxy;
        }
        public class OfficeProxy : DispatchProxy
        {
            public Func<MethodInfo, object[], object> Handler;
            protected override object Invoke(MethodInfo method, object[] args) => Handler(method, args);
        }
    }
}
