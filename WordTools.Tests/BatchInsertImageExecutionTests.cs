using System.Reflection;
using WordTools.Services;
using Xunit;
using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;

namespace WordTools.Tests;

public class BatchInsertImageExecutionTests
{
    [Fact]
    public void Planned_title_uses_the_single_physical_merged_cell_and_never_appends_rows()
    {
        string written = null;
        T Counts<T>() where T : class => Proxy<T>((method, args) => method switch
        { "get_Count" => 0, "GetEnumerator" => Array.Empty<object>().GetEnumerator(), _ => throw new InvalidOperationException(method) });
        var document = Proxy<Document>((method, args) => method == "get_Shapes" ? Counts<Shapes>() : throw new InvalidOperationException(method));
        var format = Proxy<ParagraphFormat>((method, args) => method == "set_Alignment" ? null : throw new InvalidOperationException(method));
        var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) => method switch
        {
            "set_Text" => written = (string)args[0], "get_ParagraphFormat" => format,
            "get_Text" => "\r\a", "get_Start" => 10, "get_End" => 20, "get_Document" => document,
            "get_Bookmarks" => Counts<Bookmarks>(), "get_ContentControls" => Counts<ContentControls>(),
            "get_Comments" => Counts<Comments>(), "get_Revisions" => Counts<Revisions>(),
            "get_Fields" => Counts<Fields>(), "get_InlineShapes" => Counts<InlineShapes>(),
            _ => throw new InvalidOperationException(method)
        });
        var cell = Proxy<Cell>((method, args) => method switch
        { "get_Range" => range, "get_RowIndex" => 1, "get_ColumnIndex" => 1, "get_Tables" => Counts<Tables>(), _ => throw new InvalidOperationException(method) });
        var cells = Proxy<Cells>((method, args) => method switch
        {
            "get_Count" => 1, "get_Item" when (int)args[0] == 1 => cell,
            "GetEnumerator" => new[] { cell }.GetEnumerator(),
            _ => throw new InvalidOperationException(method)
        });
        var row = Proxy<Row>((method, args) => method switch
        {
            "get_Cells" => cells, "get_Range" => range,
            _ => throw new InvalidOperationException(method)
        });
        var rows = Proxy<Rows>((method, args) => method switch
        {
            "get_Count" => 3, "get_Item" => row,
            _ => throw new InvalidOperationException("Unplanned structural mutation: " + method)
        });
        var table = Proxy<Table>((method, args) => method == "get_Rows" ? rows : throw new InvalidOperationException(method));
        int index = 1;
        Assert.True(TableDescriptionWriter.TryCreateTitleRow(table, ref index, "title", 2, out var error), error);
        Assert.Equal("title", written);
        Assert.Equal(2, index);
    }

    [Fact]
    public void Context_tracks_planned_image_identity_and_actual_execution()
    {
        Assert.NotNull(typeof(BatchInsertContext).GetProperty("ImageExecution", BindingFlags.Public | BindingFlags.Instance));
    }

    [Fact]
    public void Failed_and_cancelled_images_never_receive_descriptions_or_numbers()
    {
        var first = new PlannedImagePlacement(1, 1, "a", 0);
        var failed = new PlannedImagePlacement(1, 2, "b", 1);
        var pending = new PlannedImagePlacement(3, 1, "c", 2);
        var state = State(first, failed, pending);
        state.Complete(first, true);
        state.Complete(failed, false);
        state.CancelPending();
        Assert.True(state.ShouldWriteDescription(2, 1));
        Assert.False(state.ShouldWriteDescription(2, 2));
        Assert.False(state.ShouldWriteDescription(4, 1));
        Assert.True(state.IsRowFullyAttempted(1));
        Assert.False(state.IsRowFullyAttempted(3));
        Assert.Equal(PlannedImageExecutionState.Failed, state.GetState(failed));
        Assert.Equal(PlannedImageExecutionState.CancelledBeforeAttempt, state.GetState(pending));
    }

    [Fact]
    public void All_failed_and_zero_success_cancel_have_no_numbering_targets()
    {
        var target = new PlannedImagePlacement(1, 1, "a", 0);
        var state = State(target);
        state.Complete(target, false);
        Assert.False(state.ShouldWriteDescription(2, 1));
        state.Initialize(Plan(target));
        state.CancelPending();
        Assert.False(state.ShouldWriteDescription(2, 1));
        Assert.False(state.IsRowFullyAttempted(1));
    }

    [Fact]
    public void Same_coordinates_or_file_do_not_substitute_for_the_plan_identity()
    {
        var target = new PlannedImagePlacement(1, 1, "a", 0);
        var state = State(target);
        Assert.Throws<KeyNotFoundException>(() => state.Complete(new PlannedImagePlacement(1, 1, "a", 0), true));
        state.Complete(target, true);
        Assert.Throws<InvalidOperationException>(() => state.Complete(target, true));
    }

    [Theory]
    [InlineData("6-HDS080-3", 1, "7. 6-HDS080-3")]
    [InlineData("73-XP770-2", 2, "73-XP770-2-7")]
    [InlineData("", 1, "7.")]
    public void Planned_number_text_preserves_the_original_description(string description, int position, string expected)
        => Assert.Equal(expected, BatchInsertPlannedNumbering.PlannedNumberText(description, 7, position));

    [Theory]
    [InlineData(true, 1, "unchanged")]
    [InlineData(false, 8, "8. unchanged")]
    public void Actual_format_or_value_errors_are_rejected_even_when_a_writer_claims_success(bool native, int actualValue, string text)
    {
        var cell = NumberedCell(text, WdListType.wdListSimpleNumbering, actualValue);
        Assert.False(BatchInsertPlannedNumbering.VerifyNumberedCell(cell, native,
            WdParagraphAlignment.wdAlignParagraphCenter, 8, 1, "unchanged", out var error));
        Assert.Contains("R2C1", error);
        Assert.Contains("actual", error);
    }

    [Fact]
    public void List_cleanup_excludes_the_cell_marker_and_never_writes_text_or_deletes_fields()
    {
        var calls = new List<string>();
        bool removed = false;
        var list = Proxy<ListFormat>((method, args) =>
        {
            if (method == "RemoveNumbers") { calls.Add(method); removed = true; return null; }
            if (method == "get_ListType") return removed ? WdListType.wdListNoNumbering : WdListType.wdListSimpleNumbering;
            throw new InvalidOperationException(method);
        });
        Microsoft.Office.Interop.Word.Range range = null;
        range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
        {
            switch (method)
            {
                case "get_Duplicate": return range;
                case "get_Start": return 10;
                case "get_End": return 20;
                case "SetRange": Assert.Equal(10, args[0]); Assert.Equal(19, args[1]); calls.Add(method); return null;
                case "get_ListFormat": return list;
                default: throw new InvalidOperationException(method);
            }
        });
        var cell = Proxy<Cell>((method, args) => method == "get_Range" ? range : throw new InvalidOperationException(method));
        Assert.True(NumberingClearService.TryRemoveListNumberingFromCell(cell, out var error), error);
        Assert.Equal(new[] { "SetRange", "RemoveNumbers" }, calls);
    }

    [Fact]
    public void Residual_list_format_is_a_cleanup_failure()
    {
        var cell = NumberedCell("", WdListType.wdListSimpleNumbering, 1);
        Assert.False(NumberingClearService.TryRemoveListNumberingFromCell(cell, out var error));
        Assert.Contains("Word", error);
    }

    private static BatchInsertImageExecution State(params PlannedImagePlacement[] images)
    { var state = new BatchInsertImageExecution(); state.Initialize(Plan(images)); return state; }

    private static BatchInsertPlan Plan(params PlannedImagePlacement[] images)
        => new BatchInsertPlan(null, images, null, null, null, null, 2);

    private static Cell NumberedCell(string text, WdListType type, int value)
    {
        var list = Proxy<ListFormat>((method, args) => method switch
        {
            "get_ListType" => type, "get_ListValue" => value, "get_ListString" => value + ".", "RemoveNumbers" => null,
            _ => throw new InvalidOperationException(method)
        });
        var format = Proxy<ParagraphFormat>((method, args) => method == "get_Alignment"
            ? WdParagraphAlignment.wdAlignParagraphCenter : throw new InvalidOperationException(method));
        var fields = Proxy<Fields>((method, args) => method == "get_Count" ? 0 : throw new InvalidOperationException(method));
        Microsoft.Office.Interop.Word.Range range = null;
        range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) => method switch
        {
            "get_Duplicate" => range, "get_Start" => 10, "get_End" => 20, "SetRange" => null,
            "get_Text" => text, "get_ListFormat" => list, "get_ParagraphFormat" => format, "get_Fields" => fields,
            _ => throw new InvalidOperationException(method)
        });
        return Proxy<Cell>((method, args) => method switch
        {
            "get_Range" => range, "get_RowIndex" => 2, "get_ColumnIndex" => 1,
            _ => throw new InvalidOperationException(method)
        });
    }

    private static T Proxy<T>(Func<string, object[], object> handler) where T : class
    {
        var value = DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
        ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)value).Handler = (method, args) => handler(method.Name, args);
        return value;
    }
}
