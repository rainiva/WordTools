using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.CompilerServices;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
using Xunit;
using WordRange = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Tests;

public class BatchInsertStrictTargetGuardTests
{
    [Theory]
    [InlineData("Text")]
    [InlineData("Bookmarks")]
    [InlineData("ContentControls")]
    [InlineData("Comments")]
    [InlineData("Revisions")]
    [InlineData("Fields")]
    [InlineData("InlineShapes")]
    [InlineData("Shapes")]
    [InlineData("Tables")]
    public void Unreadable_target_is_rejected_before_list_or_content_mutation(string unreadable)
    {
        var fixture = new TargetFixture(unreadable);
        Assert.False(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, fixture.ImagePlan, false, out var error));
        Assert.Contains(unreadable, error);
        Assert.Empty(fixture.Mutations);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Untrusted_sequence_and_mixed_fields_are_rejected_before_cleanup(bool mixed)
    {
        var fixture = new TargetFixture(null, mixed ? 2 : 1);
        Assert.False(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, fixture.ImagePlan, false, out var error));
        Assert.Contains("field", error, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(fixture.Mutations);
    }

    [Fact]
    public void Planned_image_replacement_does_not_enter_legacy_sequence_deletion()
    {
        var fixture = new TargetFixture(null, 1);
        var method = typeof(WordBatchInsertNormalPlanActions).GetMethod("TryPreparePlannedTargetCell", BindingFlags.NonPublic | BindingFlags.Static);
        var result = (bool)method.Invoke(null, new object[] { fixture.Cell,
            new TableCellSnapshot(1, 1, TableCellContentKind.Field, "1"), null });
        Assert.False(result);
        Assert.Empty(fixture.Mutations);
    }

    [Fact]
    public void Readable_object_free_target_with_no_floating_shapes_can_be_cleaned()
    {
        var fixture = new TargetFixture();
        Assert.True(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, fixture.ImagePlan, false, out var error), error);
        Assert.Empty(fixture.Mutations);
    }

    [Theory]
    [InlineData(PlannedNumberingCellRole.Image)]
    [InlineData(PlannedNumberingCellRole.Title)]
    [InlineData(PlannedNumberingCellRole.Description)]
    [InlineData(PlannedNumberingCellRole.NaPlaceholder)]
    [InlineData(PlannedNumberingCellRole.UnusedOwnedCell)]
    public void Every_role_refuses_unproven_field_ownership_without_mutating(object role)
    {
        var fixture = new TargetFixture(null, 1);
        Assert.False(BatchInsertNumberingBoundary.TryValidateTargetCell(fixture.Cell,
            (PlannedNumberingCellRole)role, out _, out var error));
        Assert.Contains("field", error, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(fixture.Mutations);
    }

    [Theory]
    [InlineData("Bookmarks", 0)]
    [InlineData(null, 1)]
    public void Readonly_capture_refuses_invalid_existing_target_before_any_write_or_undo_is_needed(string unreadable, int fields)
    {
        var fixture = new TargetFixture(unreadable, fields);
        Assert.False(BatchInsertNumberingBoundary.TryCapture(fixture.Context, fixture.ImagePlan, out var error));
        Assert.NotEmpty(error);
        Assert.Null(fixture.Context.NumberingBoundary);
        Assert.Empty(fixture.Mutations);
    }

    [Fact]
    public void Planned_na_writer_rejects_fields_without_clearing_their_visible_result()
    {
        var fixture = new TargetFixture(null, 2);
        Assert.False(TableDescriptionWriter.TryFillEmptyCellsWithNA(fixture.Context.Table, 1, 1, 1, out var error));
        Assert.Contains("field", error, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(fixture.Mutations);
    }

    [Fact]
    public void Unnumbered_blank_title_below_photo_is_writable_but_not_a_passive_caption()
    {
        var fixture = new TargetFixture(rowIndex: 2, precedingPhoto: true);
        Assert.False(BatchInsertNumberingBoundary.IsProvenEmpty(fixture.Context.Table, fixture.Cell));
        Assert.True(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, TitlePlan(2), true, out var error), error);
        Assert.Empty(fixture.Mutations);
    }

    [Fact]
    public void Existing_numbered_blank_caption_below_photo_is_not_reused_as_title()
    {
        var fixture = new TargetFixture(rowIndex: 2, precedingPhoto: true, listType: WdListType.wdListSimpleNumbering);
        Assert.False(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, TitlePlan(2), true, out _));
        Assert.Empty(fixture.Mutations);
    }

    [Fact]
    public void Owned_blank_title_can_clear_inherited_numbering_below_old_photo()
    {
        var fixture = new TargetFixture(rowIndex: 2, precedingPhoto: true, listType: WdListType.wdListSimpleNumbering, owned: true);
        Assert.True(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, TitlePlan(2), true, out var error), error);
        Assert.Equal(new[] { "RemoveNumbers" }, fixture.Mutations);
    }

    [Fact]
    public void Nonempty_title_target_is_rejected_even_when_the_row_is_owned()
    {
        var fixture = new TargetFixture(text: "existing title", owned: true);
        Assert.False(BatchInsertNumberingBoundary.TryCleanup(fixture.Context, TitlePlan(1), true, out _));
        Assert.Empty(fixture.Mutations);
    }

    private static BatchInsertPlan TitlePlan(int row) => new(null, null, null, null, null,
        new[] { new PlannedTableMutation(PlannedTableMutationKind.CreateTitleRow, row, 2) }, 2);

    [Theory]
    [InlineData(true, 0, true)]
    [InlineData(false, 0, true)]
    [InlineData(true, 1, false)]
    public void Shared_description_writer_requires_image_success_and_protects_fields(bool imageSuccess, int fields, bool expected)
    {
        var fixture = new TargetFixture(fieldCount: fields, rowIndex: 2);
        var plan = new BatchInsertPlan(null, fixture.ImagePlan.Images,
            new[] { new PlannedCellWrite(2, 1, "caption", PlannedCellWriteKind.Description) },
            null, null, null, 2);
        var execution = new BatchInsertImageExecution();
        execution.Initialize(plan);
        execution.Complete(plan.Images[0], imageSuccess);
        Assert.Equal(expected, TableDescriptionWriter.TryWritePlannedDescriptions(
            fixture.Context.Table, plan, execution, () => fixture.Mutations.Add("Mark"), out _));
        Assert.Equal(imageSuccess && fields == 0
            ? new[] { "Mark", "WriteText", "Mark", "Alignment", "Mark", "Vertical" }
            : Array.Empty<string>(), fixture.Mutations);
    }

    private sealed class TargetFixture
    {
        internal readonly List<string> Mutations = new();
        internal readonly Cell Cell;
        internal readonly BatchInsertContext Context;
        internal readonly BatchInsertPlan ImagePlan = new(null, new[] { new PlannedImagePlacement(1, 1, "a", 0) }, null, null, null, null, 2);

        internal TargetFixture(string unreadable = null, int fieldCount = 0, int rowIndex = 1,
            bool precedingPhoto = false, WdListType listType = WdListType.wdListNoNumbering,
            string text = "\r\a", bool owned = false)
        {
            T Counts<T>(string name, int count = 0) where T : class => Proxy<T>((method, args) =>
            {
                if (name == unreadable) throw new InvalidOperationException("Unreadable " + name);
                if (method == "get_Count") return count;
                if (method == "GetEnumerator") return Array.Empty<object>().GetEnumerator();
                throw new InvalidOperationException(name + "." + method);
            });
            Field FieldAt(int index) => Proxy<Field>((method, args) => method switch
            {
                "get_Type" => index == 1 ? WdFieldType.wdFieldSequence : WdFieldType.wdFieldDate,
                "Delete" => Mutate("DeleteField"),
                _ => throw new InvalidOperationException("Field." + method)
            });
            var fields = Proxy<Fields>((method, args) =>
            {
                if (unreadable == "Fields") throw new InvalidOperationException("Unreadable Fields");
                return method switch
                {
                    "get_Count" => fieldCount, "get_Item" => FieldAt((int)args[0]),
                    "GetEnumerator" => (fieldCount == 0 ? Array.Empty<Field>() : new[] { FieldAt(1) }).GetEnumerator(),
                    _ => throw new InvalidOperationException("Fields." + method)
                };
            });
            var document = Proxy<Document>((method, args) => method == "get_Shapes" ? Counts<Shapes>("Shapes") : throw new InvalidOperationException(method));
            var list = Proxy<ListFormat>((method, args) => method switch
            {
                "RemoveNumbers" => RemoveList(), "get_ListType" => listType,
                _ => throw new InvalidOperationException(method)
            });
            WordRange range = null;
            range = Proxy<WordRange>((method, args) => method switch
            {
                "get_Text" => unreadable == "Text" ? throw new InvalidOperationException("Unreadable Text") : text,
                "get_Duplicate" => range, "get_Start" => 10, "get_End" => 20, "SetRange" => null,
                "get_InlineShapes" => Counts<InlineShapes>("InlineShapes"), "get_ShapeRange" => Counts<ShapeRange>("ShapeRange"),
                "get_ContentControls" => Counts<ContentControls>("ContentControls"), "get_Bookmarks" => Counts<Bookmarks>("Bookmarks"),
                "get_Comments" => Counts<Comments>("Comments"), "get_Revisions" => Counts<Revisions>("Revisions"),
                "get_Fields" => fields, "get_Document" => document, "get_ListFormat" => list,
                "get_ParagraphFormat" => Proxy<ParagraphFormat>((name, values) => name == "set_Alignment"
                    && (WdParagraphAlignment)values[0] == WdParagraphAlignment.wdAlignParagraphCenter
                    ? Mutate("Alignment") : throw new InvalidOperationException(name)),
                "set_Text" => Mutate("WriteText"),
                _ => throw new InvalidOperationException("Range." + method)
            });
            Cell = Proxy<Cell>((method, args) => method switch
            {
                "get_Range" => range, "get_RowIndex" => rowIndex, "get_ColumnIndex" => 1, "get_Tables" => Counts<Tables>("Tables"),
                "set_VerticalAlignment" => (WdCellVerticalAlignment)args[0] == WdCellVerticalAlignment.wdCellAlignVerticalCenter
                    ? Mutate("Vertical") : throw new InvalidOperationException(method),
                _ => throw new InvalidOperationException("Cell." + method)
            });
            var cells = Proxy<Cells>((method, args) => method switch
            {
                "get_Count" => 2, "get_Item" => Cell, "GetEnumerator" => new[] { Cell }.GetEnumerator(),
                _ => throw new InvalidOperationException(method)
            });
            var row = Proxy<Row>((method, args) => method == "get_Cells" ? cells : throw new InvalidOperationException(method));
            var rows = Proxy<Rows>((method, args) => method switch { "get_Count" => 1, "get_Item" => row, _ => throw new InvalidOperationException(method) });
            var precedingRange = Proxy<WordRange>((method, _) => method switch
            {
                "get_InlineShapes" => Counts<InlineShapes>("PriorImages", precedingPhoto ? 1 : 0),
                "get_Start" => 0, "get_End" => 9,
                _ => throw new InvalidOperationException("PrecedingRange." + method)
            });
            var precedingCell = Proxy<Cell>((method, _) => method == "get_Range" ? precedingRange : throw new InvalidOperationException(method));
            var table = Proxy<Table>((method, args) => method switch
            {
                "Cell" => (int)args[0] == rowIndex ? Cell : precedingCell,
                "get_Rows" => rows, "get_Columns" => Counts<Columns>("Columns", 2), "get_Range" => range,
                _ => throw new InvalidOperationException("Table." + method)
            });
            // This test exercises the cleanup boundary only; no application or recovery objects are needed.
            Context = (BatchInsertContext)RuntimeHelpers.GetUninitializedObject(typeof(BatchInsertContext));
            typeof(BatchInsertContext).GetField("<Table>k__BackingField", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(Context, table);
            typeof(BatchInsertContext).GetField("<OwnedRowIndices>k__BackingField", BindingFlags.NonPublic | BindingFlags.Instance)
                .SetValue(Context, owned ? new HashSet<int> { rowIndex } : new HashSet<int>());
            object RemoveList() { listType = WdListType.wdListNoNumbering; return Mutate("RemoveNumbers"); }
        }

        private object Mutate(string name) { Mutations.Add(name); return null; }
    }

    private static T Proxy<T>(Func<string, object[], object> handler) where T : class
    {
        var value = DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
        ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)value).Handler = (method, args) => handler(method.Name, args);
        return value;
    }
}
