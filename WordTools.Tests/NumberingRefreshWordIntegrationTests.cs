using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using Xunit;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Tests
{
    public class NumberingRefreshWordIntegrationTests
    {
        [NumberingScopeWordTheory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void Real_word_repairs_only_chosen_scope_and_one_undo_restores_captions(bool wholeTable, bool native)
        {
            Exception failure = null;
            string stage = "create Word application";
            var thread = new Thread(() =>
            {
                Word.Application word = null;
                Word.Document doc = null;
                try
                {
                    word = new Word.Application();
                    stage = "configure Word application";
                    word.Visible = false;
                    word.DisplayAlerts = WdAlertLevel.wdAlertsNone;
                    stage = "create scratch document";
                    doc = word.Documents.Add();
                    stage = "create scratch table";
                    var table = doc.Tables.Add(doc.Range(0, 0), 4, 2);
                    string image = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
                        "..", "..", "..", "..", "automation", "assets", "test-small.jpg"));
                    stage = "insert fixture images";
                    for (int row = 1; row <= 3; row += 2)
                        for (int col = 1; col <= 2; col++)
                        {
                            var range = table.Cell(row, col).Range;
                            range.Collapse(WdCollapseDirection.wdCollapseStart);
                            var shape = doc.InlineShapes.AddPicture(image, false, true, range);
                            shape.Width = 8;
                            shape.Height = 8;
                        }
                    if (native) Assert.True(TableNumberingService.InsertNativeNumber(table, 4, 2, doc,
                        WdParagraphAlignment.wdAlignParagraphCenter, 4));
                    doc.Activate();
                    table.Cell(4, 1).Range.Select();
                    string before = Fingerprint(table);
                    var host = new WordHost(word);
                    stage = "refresh selected scope";
                    new NumberingRefreshService(host, host, start => wholeTable ? 1 : start)
                        .RefreshFromCurrentSelection();

                    stage = "verify captions and single Undo";
                    Assert.Empty(host.Errors);
                    Assert.Equal(wholeTable ? 1 : (int?)null, Number(table.Cell(2, 1)));
                    Assert.Equal(wholeTable ? 2 : (int?)null, Number(table.Cell(2, 2)));
                    Assert.Equal(3, Number(table.Cell(4, 1)));
                    Assert.Equal(4, Number(table.Cell(4, 2)));
                    Assert.True(doc.Undo());
                    Assert.Equal(before, Fingerprint(table));
                }
                catch (Exception ex) { failure = ex; }
                finally
                {
                    // This test owns a new Word instance and unsaved scratch document only.
                    stage = "close scratch document";
                    try { if (doc != null) doc.Close(WdSaveOptions.wdDoNotSaveChanges); }
                    finally
                    {
                        if (word != null)
                        {
                            stage = "quit owned Word application";
                            word.Quit(WdSaveOptions.wdDoNotSaveChanges);
                            Marshal.FinalReleaseComObject(word);
                        }
                    }
                }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            Assert.True(thread.Join(TimeSpan.FromSeconds(45)), "Word scope validation timed out at: " + Volatile.Read(ref stage));
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }

        private static int? Number(Word.Cell cell)
        {
            var range = cell.Range;
            if (range.ListFormat.ListType != WdListType.wdListNoNumbering) return range.ListFormat.ListValue;
            string text = range.Text.Trim('\r', '\a', ' ');
            return int.TryParse(text.TrimEnd('.'), out int number) ? number : (int?)null;
        }

        private static string Fingerprint(Word.Table table)
        {
            var cells = new List<string>();
            for (int row = 1; row <= 4; row++)
                for (int col = 1; col <= 2; col++)
                {
                    var range = table.Cell(row, col).Range;
                    cells.Add(range.Text + "|" + range.ListFormat.ListType + "|" + range.ListFormat.ListString);
                }
            return string.Join("\n", cells);
        }

        private sealed class WordHost : IWordApplicationContext, INotificationService
        {
            internal readonly List<string> Errors = new();
            internal WordHost(Word.Application word) { Application = word; }
            public Word.Application Application { get; }
            public bool ScreenUpdating { get => Application.ScreenUpdating; set => Application.ScreenUpdating = value; }
            public void DoEvents() => System.Windows.Forms.Application.DoEvents();
            public void SetStatusBar(string text) => Application.StatusBar = text;
            public void ShowInformation(string message, string title) { }
            public void ShowWarning(string message, string title) => Errors.Add(message);
            public void ShowError(string message, string title) => Errors.Add(message);
            public DialogResult ShowQuestion(string message, string title, MessageBoxButtons buttons, MessageBoxIcon icon)
                => throw new InvalidOperationException(message);
        }
    }

    public sealed class NumberingScopeWordTheoryAttribute : TheoryAttribute
    {
        public NumberingScopeWordTheoryAttribute()
        {
            if (Environment.GetEnvironmentVariable("WORDTOOLS_REAL_WORD_SCOPE_VALIDATION") != "1")
                Skip = "Set WORDTOOLS_REAL_WORD_SCOPE_VALIDATION=1 to run isolated real-Word scope and undo checks";
        }
    }
}
