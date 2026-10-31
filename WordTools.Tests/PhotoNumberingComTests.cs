using System.Reflection;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Numbering;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using Xunit;
using WordRange = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Tests
{
    public class PhotoNumberingComTests
    {
        [Theory]
        [InlineData("text", 2)]
        [InlineData("text", 3)]
        [InlineData("text", 4)]
        [InlineData("native", 2)]
        [InlineData("native", 3)]
        [InlineData("native", 4)]
        [InlineData("seq", 2)]
        [InlineData("seq", 3)]
        [InlineData("seq", 4)]
        public void Same_row_preceding_caption_is_read_before_insertion_even_in_row_one(string kind, int width)
        {
            var fixture = new PhotoTable(width);
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, kind, 85);
            Assert.True(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 1, width,
                out int next, out string source, out string error, width - 1, true), error);
            Assert.Equal(86, next);
            Assert.Contains("第 2 行第 1 列", source);
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData("native", true, 86)]
        [InlineData("bullet", true, 1)]
        [InlineData("seq", true, 86)]
        [InlineData("otherseq", false, 1)]
        [InlineData("suffix", false, 1)]
        [InlineData("model", true, 1)]
        public void Only_trusted_caption_formats_supply_a_start(string kind, bool accepted, int expected)
        {
            var fixture = new PhotoTable(2);
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, kind, 85);
            Assert.Equal(accepted, NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 2,
                out int next, out _, out _));
            if (accepted) Assert.Equal(expected, next);
            Assert.Equal(0, fixture.Writes);
        }

        [Fact]
        public void Unpaired_template_labels_and_na_do_not_supply_numbers()
        {
            var fixture = new PhotoTable(2);
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, "text", 85);
            fixture.Caption(4, 2, "native", 73);
            fixture.Text(3, 1, "group title");
            fixture.Text(4, 1, "N/A");
            Assert.Equal(86, TableNumberingService.CalculateNextSequenceNumber(fixture.Table, 5));
        }

        [Fact]
        public void Inaccessible_cell_refuses_instead_of_falling_back_to_one()
        {
            var fixture = new PhotoTable(2) { UnreadableRow = 2 };
            Assert.False(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 2,
                out _, out _, out string error));
            Assert.Contains("第 2 行", error);
            Assert.Throws<InvalidOperationException>(() => TableNumberingService.CalculateNextSequenceNumber(fixture.Table, 3));
        }

        [Fact]
        public void Merged_title_is_excluded_and_merged_possible_caption_refuses()
        {
            var fixture = new PhotoTable(2) { MergedRow = 3 };
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, "text", 85);
            fixture.Text(3, 1, "title");
            Assert.Equal(86, TableNumberingService.CalculateNextSequenceNumber(fixture.Table, 4));
            fixture.MergedRow = 2;
            Assert.False(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 2, out _, out _, out _));
        }

        [Theory]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Full_width_unnumbered_centered_group_title_after_photo_does_not_block_number_scan(int width)
        {
            var fixture = new PhotoTable(width) { MergedRow = 4 };
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, "text", 85);
            fixture.Photo(3, 1);
            fixture.Text(4, 1, "73-XP770-2");
            Assert.True(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 5, width,
                out var next, out var source, out var error), error);
            Assert.Equal(86, next);
            Assert.Contains("第 2 行第 1 列", source);
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData("text")]
        [InlineData("native")]
        [InlineData("seq")]
        public void Merged_numbered_possible_caption_after_photo_remains_ambiguous(string kind)
        {
            var fixture = new PhotoTable(2) { MergedRow = 2 };
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, kind, 85);
            Assert.False(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 2, out _, out _, out _));
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData("protected")]
        [InlineData("partial")]
        [InlineData("not_centered")]
        [InlineData("unreadable")]
        public void Merged_text_without_complete_title_evidence_is_not_silently_skipped(string failure)
        {
            var fixture = new PhotoTable(2) { MergedRow = 2 };
            fixture.Photo(1, 1);
            fixture.Text(2, 1, "73-XP770-2");
            if (failure == "protected") fixture.ProtectedRow = 2;
            if (failure == "partial") fixture.MergedCellWidth = 100f;
            if (failure == "not_centered") fixture.MergedAlignment = WdParagraphAlignment.wdAlignParagraphLeft;
            if (failure == "unreadable") fixture.UnreadableRow = 2;
            Assert.False(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 2, out _, out _, out _));
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData(2, false)]
        [InlineData(3, false)]
        [InlineData(4, false)]
        [InlineData(2, true)]
        [InlineData(3, true)]
        [InlineData(4, true)]
        [InlineData(2, false, true)]
        [InlineData(3, false, true)]
        [InlineData(4, false, true)]
        [InlineData(2, true, true)]
        [InlineData(3, true, true)]
        [InlineData(4, true, true)]
        public void Unnumbered_model_matching_group_heading_is_skipped_without_using_its_suffix(int width, bool repeatedPair, bool relativeTitle = false)
        {
            var fixture = new PhotoTable(width) { MergedRow = 3 };
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, "text", 58);
            fixture.Text(3, 1, relativeTitle ? @"workshop\73-XP770-2" : "73-XP770-2");
            fixture.Photo(4, 1);
            fixture.Text(5, 1, "XP770-2");
            if (repeatedPair)
            {
                fixture.Photo(6, 1);
                fixture.Text(7, 1, "XP770-2");
            }
            Assert.True(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, repeatedPair ? 8 : 6, width,
                out var next, out var source, out var error), error);
            Assert.Equal(59, next);
            Assert.Contains("第 2 行第 1 列", source);
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        [InlineData(2, true)]
        [InlineData(3, true)]
        [InlineData(4, true)]
        public void Group_model_without_any_prior_number_starts_at_one_not_model_suffix(int width, bool relativeTitle = false)
        {
            var fixture = new PhotoTable(width) { MergedRow = 1 };
            fixture.Text(1, 1, relativeTitle ? @"workshop\73-XP770-2" : "73-XP770-2");
            fixture.Photo(2, 1);
            fixture.Text(3, 1, "XP770-2");
            Assert.True(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 4, width,
                out var next, out _, out var error), error);
            Assert.Equal(1, next);
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData("different_model")]
        [InlineData("number_after")]
        [InlineData("protected_heading")]
        [InlineData("unreadable_heading")]
        [InlineData("partial_heading")]
        [InlineData("left_heading")]
        [InlineData("native_heading")]
        [InlineData("seq_heading")]
        [InlineData("blank_gap")]
        [InlineData("mixed_photo_other_column")]
        [InlineData("different_model", true)]
        [InlineData("number_after", true)]
        [InlineData("protected_heading", true)]
        [InlineData("unreadable_heading", true)]
        [InlineData("partial_heading", true)]
        [InlineData("left_heading", true)]
        [InlineData("native_heading", true)]
        [InlineData("seq_heading", true)]
        [InlineData("blank_gap", true)]
        [InlineData("mixed_photo_other_column", true)]
        public void Suffix_without_complete_matching_group_evidence_remains_ambiguous(string failure, bool relativeTitle = false)
        {
            var fixture = new PhotoTable(2) { MergedRow = 3 };
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, "text", 58);
            fixture.Text(3, 1, relativeTitle ? @"workshop\73-XP770-2" : "73-XP770-2");
            fixture.Photo(4, 1);
            fixture.Text(5, 1, "XP770-2");
            if (failure == "different_model") fixture.Text(5, 1, "HDS080-3");
            if (failure == "number_after") fixture.Text(5, 1, "XP770-2-86");
            if (failure == "protected_heading") fixture.ProtectedRow = 3;
            if (failure == "unreadable_heading") fixture.UnreadableRow = 3;
            if (failure == "partial_heading") fixture.MergedCellWidth = 100f;
            if (failure == "left_heading") fixture.MergedAlignment = WdParagraphAlignment.wdAlignParagraphLeft;
            if (failure == "native_heading") fixture.Caption(3, 1, "native", 73);
            if (failure == "seq_heading") fixture.Caption(3, 1, "seq", 73);
            if (failure == "blank_gap")
            {
                fixture.Photo(7, 1);
                fixture.Text(8, 1, "XP770-2");
            }
            if (failure == "mixed_photo_other_column")
            {
                fixture.ObjectRow = 4;
                fixture.ObjectKind = "ole";
                fixture.Photo(4, 2);
                fixture.Text(5, 1, "");
                fixture.Text(5, 2, "XP770-2");
            }
            Assert.False(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, failure == "blank_gap" ? 9 : 6, 2,
                out _, out _, out _));
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, true)]
        public void Disabled_numbering_and_inserted_default_description_do_not_read_displaced_ambiguity(bool auto, bool insertDefault)
        {
            var fixture = new PhotoTable(2) { UnreadableRow = 2 };
            fixture.Photo(1, 1);
            var target = new BatchInsertTarget(fixture.Document, fixture.Table,
                new BatchInsertTargetIdentity("doc", 1, 200, 1, 2, 110));
            var request = new BatchInsertRequest(BatchInsertSourceMode.SelectedFiles, "", new BatchInsertGroup[0],
                BatchInsertOptions.Create(2, true, 30, BatchDescriptionMode.Manual, needAutoNumbering: auto));
            var plan = new BatchInsertPlan(insertDefault ? new[] { new PlannedRowInsertion(2, PlannedRowKind.DescriptionRow) } : null,
                null, null, null, null, null, 2);
            var prepared = new BatchInsertPreparedRun(plan, new BatchInsertPlanningGroup[0], new (string, string)[0], null, BatchInsertColumnAction.Keep);
            Assert.Equal(1, BatchInsertNumberingStart.CalculateNextSequenceNumber(fixture.Table, target, request, prepared, out _));
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData("ole", 1)]
        [InlineData("ole", 2)]
        [InlineData("chart", 1)]
        [InlineData("chart", 2)]
        [InlineData("textbox", 1)]
        [InlineData("textbox", 2)]
        [InlineData("unreadable", 1)]
        [InlineData("unreadable", 2)]
        public void Nonphoto_or_unreadable_objects_make_caption_ambiguous(string kind, int objectRow)
        {
            var fixture = new PhotoTable(2) { ObjectRow = objectRow, ObjectKind = kind };
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, "native", 85);
            Assert.False(NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 2, out _, out _, out _));
            Assert.Equal(0, fixture.Writes);
        }

        [Theory]
        [InlineData("text", false)]
        [InlineData("native", false)]
        [InlineData("seq", true)]
        public void Single_column_caption_requires_explicit_photo_provenance(string kind, bool accepted)
        {
            var fixture = new PhotoTable(1);
            fixture.Photo(1, 1);
            fixture.Caption(2, 1, kind, 85);
            Assert.Equal(accepted, NumberingScanService.TryCalculateNextSequenceNumber(fixture.Table, 3, 1, out _, out _, out _));
        }

        internal sealed class PhotoTable
        {
            private sealed class Data { internal bool Photo; internal string Text = ""; internal string Kind = "text"; internal int Number; }
            private readonly Dictionary<(int, int), Data> _data = new();
            internal readonly Table Table;
            internal readonly Document Document;
            internal int Writes;
            internal int UnreadableRow;
            internal int ProtectedRow;
            internal int MergedRow;
            internal float MergedCellWidth;
            internal WdParagraphAlignment MergedAlignment = WdParagraphAlignment.wdAlignParagraphCenter;
            internal int ObjectRow;
            internal string ObjectKind;
            internal int UnreadableFormatRow;
            internal int FailRowsAfter = int.MaxValue;
            internal int RowCountReads;
            internal bool AutoFit = true;
            internal Action BeforeAutoFitSet;
            private readonly int _width;
            internal PhotoTable(int width)
            {
                _width = width;
                var shapes = Proxy<Shapes>((method, _) =>
                {
                    var actual = ObjectKind == "textbox" ? new[] { Proxy<Shape>((member, _) => member.Name == "get_Anchor"
                        ? Proxy<WordRange>((_, _) => ObjectRow * 100 + 11)
                        : Microsoft.Office.Core.MsoShapeType.msoTextBox) } : Array.Empty<Shape>();
                    return method.Name == "GetEnumerator" ? actual.GetEnumerator() : actual.Length;
                });
                var paragraphs = Proxy<Paragraphs>((method, _) => method.Name == "GetEnumerator" ? Array.Empty<Paragraph>().GetEnumerator() : 0);
                Document = Proxy<Document>((method, _) => method.Name switch
                {
                    "get_Shapes" => shapes, "get_Paragraphs" => paragraphs,
                    _ => throw new InvalidOperationException(method.Name)
                });
                Table = Proxy<Table>((method, args) => method.Name switch
                {
                    "get_Columns" => Proxy<Columns>((_, _) => width),
                    "get_AllowAutoFit" => AutoFit,
                    "set_AllowAutoFit" => SetAutoFit((bool)args[0]),
                    "Cell" => CellAt((int)args[0], (int)args[1]),
                    "get_Rows" => Proxy<Rows>((member, indices) => member.Name == "get_Count"
                        ? ++RowCountReads > FailRowsAfter ? throw new InvalidOperationException("Rows reread failed") : 10
                        : RowAt((int)indices[0])),
                    "get_Range" => RangeAt(1, 1),
                    _ => throw new InvalidOperationException(method.Name)
                });
            }
            internal void Photo(int row, int column) => Get(row, column).Photo = true;
            private object SetAutoFit(bool value) { BeforeAutoFitSet?.Invoke(); Writes++; AutoFit = value; return null; }
            internal void Text(int row, int column, string text) => Get(row, column).Text = text;
            internal void Caption(int row, int column, string kind, int number)
            {
                var data = Get(row, column); data.Kind = kind; data.Number = number;
                data.Text = kind switch { "text" => number + ". caption", "suffix" => "model-3", "model" => "1.2 型号", _ => "" };
            }
            private Data Get(int row, int column)
            {
                if (!_data.TryGetValue((row, column), out var data)) _data[(row, column)] = data = new Data();
                return data;
            }
            private Row RowAt(int row)
            {
                int count = row == MergedRow ? 1 : _width;
                var cells = Enumerable.Range(1, count).Select(c => CellAt(row, c)).ToArray();
                return Proxy<Row>((method, _) =>
                {
                    if (row == UnreadableFormatRow && method.Name == "get_Height") throw new InvalidOperationException("Unreadable row format");
                    return method.Name switch
                    {
                        "get_Cells" => Proxy<Cells>((member, args) => member.Name == "get_Count" ? count
                            : member.Name == "get_Item" ? cells[(int)args[0] - 1] : cells.GetEnumerator()),
                        "get_Height" => 20f, "get_HeightRule" => WdRowHeightRule.wdRowHeightAuto,
                        "get_Range" => RangeAt(row, 1),
                        "get_Shading" => Proxy<Shading>((_, _) => WdColor.wdColorAutomatic),
                        _ => throw new InvalidOperationException(method.Name)
                    };
                });
            }
            private Cell CellAt(int row, int column) => Proxy<Cell>((method, _) => method.Name switch
            {
                "get_Range" => RangeAt(row, column), "get_RowIndex" => row, "get_ColumnIndex" => column,
                "get_Tables" => Proxy<Tables>((_, _) => 0),
                "get_Width" => row == MergedRow ? MergedCellWidth > 0 ? MergedCellWidth : _width * 100f : 100f,
                _ => throw new InvalidOperationException(method.Name)
            });
            private WordRange RangeAt(int row, int column)
            {
                var data = Get(row, column);
                WordRange range = null;
                var fields = new List<Field>();
                if (data.Kind == "seq" || data.Kind == "otherseq") fields.Add(Proxy<Field>((method, _) => method.Name switch
                {
                    "get_Type" => WdFieldType.wdFieldSequence,
                    "get_Code" => Proxy<WordRange>((_, _) => data.Kind == "seq" ? " SEQ Photo \\* ARABIC " : " SEQ Invoice "),
                    "get_Result" => Proxy<WordRange>((_, _) => data.Number.ToString()),
                    _ => throw new InvalidOperationException(method.Name)
                }));
                var list = Proxy<ListFormat>((method, _) => method.Name switch
                {
                    "get_ListType" => data.Kind == "native" ? WdListType.wdListSimpleNumbering : data.Kind == "bullet" ? WdListType.wdListBullet : WdListType.wdListNoNumbering,
                    "get_ListValue" => data.Number,
                    "get_ListLevelNumber" => 1,
                    "get_ListTemplate" => Proxy<ListTemplate>((_, _) => Proxy<ListLevels>((_, _) => Proxy<ListLevel>((_, _) => WdListNumberStyle.wdListNumberStyleArabic))),
                    _ => throw new InvalidOperationException(method.Name)
                });
                range = Proxy<WordRange>((method, _) =>
                {
                    if (row == UnreadableRow && method.Name == "get_Text") throw new InvalidOperationException("unreadable");
                    if (method.Name.StartsWith("set_")) { Writes++; throw new InvalidOperationException("Unexpected write"); }
                    return method.Name switch
                    {
                        "get_Duplicate" => range, "get_Start" => row * 100 + column * 10, "get_End" => row * 100 + column * 10 + 9,
                        "get_Text" => data.Text + "\r\a", "SetRange" => null, "get_Document" => Document, "get_ListFormat" => list,
                        "get_InlineShapes" => Proxy<InlineShapes>((member, _) =>
                        {
                            var items = new List<InlineShape>();
                            if (data.Photo) items.Add(Proxy<InlineShape>((_, _) => WdInlineShapeType.wdInlineShapePicture));
                            if (row == ObjectRow && column == 1 && ObjectKind != "textbox") items.Add(Proxy<InlineShape>((_, _) =>
                                ObjectKind == "unreadable" ? throw new InvalidOperationException("Unreadable object type")
                                : ObjectKind == "ole" ? WdInlineShapeType.wdInlineShapeEmbeddedOLEObject : WdInlineShapeType.wdInlineShapeChart));
                            return member.Name == "get_Count" ? items.Count : items.GetEnumerator();
                        }),
                        "get_Fields" => Proxy<Fields>((member, _) => member.Name == "get_Count" ? fields.Count : fields.GetEnumerator()),
                        "get_Bookmarks" => Proxy<Bookmarks>((_, _) => 0),
                        "get_ContentControls" => Proxy<ContentControls>((_, _) => row == ProtectedRow ? 1 : 0),
                        "get_Comments" => Proxy<Comments>((_, _) => 0), "get_Revisions" => Proxy<Revisions>((_, _) => 0),
                        "get_Tables" => Proxy<Tables>((_, _) => 1),
                        "get_ParagraphFormat" => Proxy<ParagraphFormat>((_, _) => row == MergedRow ? MergedAlignment : WdParagraphAlignment.wdAlignParagraphCenter),
                        _ => throw new InvalidOperationException(method.Name)
                    };
                });
                return range;
            }
        }

        private static T Proxy<T>(Func<MethodInfo, object[], object> invoke) where T : class
        {
            var proxy = DispatchProxy.Create<T, WordProxy>();
            ((WordProxy)(object)proxy).Handler = invoke;
            return proxy;
        }
        public class WordProxy : DispatchProxy
        {
            public Func<MethodInfo, object[], object> Handler;
            protected override object Invoke(MethodInfo method, object[] args) => Handler(method, args);
        }
    }
}
