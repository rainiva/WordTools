using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Images;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class ImageCellWriterContractTests
    {
        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Overwrite_deletes_only_contained_floating_shapes_in_reverse_order(bool useContext, bool failText)
        {
            var host = new PictureHost();
            var deleted = new List<int>();
            var anchors = new[] { new[] { 9, 15 }, new[] { 10, 20 }, new[] { 11, 19 }, new[] { 15, 21 } };
            host.FloatingShapes = Proxy<Shapes>((method, args) =>
            {
                if (method.Name == "get_Count") return anchors.Length;
                Assert.Equal("get_Item", method.Name);
                int index = (int)args[0];
                var anchor = Proxy<Microsoft.Office.Interop.Word.Range>((anchorMethod, anchorArgs) =>
                {
                    if (anchorMethod.Name == "get_Start") return anchors[index - 1][0];
                    Assert.Equal("get_End", anchorMethod.Name);
                    return anchors[index - 1][1];
                });
                return Proxy<Shape>((shapeMethod, shapeArgs) =>
                {
                    if (shapeMethod.Name == "get_Anchor") return anchor;
                    Assert.Equal("Delete", shapeMethod.Name);
                    deleted.Add(index);
                    if (index == 3) throw new COMException("delete failed");
                    return null;
                });
            });
            var inline = Proxy<InlineShapes>((method, args) => 0);
            int clears = 0;
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
            {
                if (method.Name == "get_InlineShapes") return inline;
                if (method.Name == "get_Start") return 10;
                if (method.Name == "get_End") return 20;
                Assert.Equal("set_Text", method.Name);
                clears++;
                if (failText) throw new COMException("text failed");
                return null;
            });
            var cell = Proxy<Cell>((method, args) => range);
            var context = useContext ? new ImageInsertionBatchContext() : null;
            var writer = new WordImageCellWriter(host);
            var clear = typeof(WordImageCellWriter).GetMethod("ClearCellContentForOverwrite",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance,
                null, new[] { typeof(Cell), typeof(ImageInsertionBatchContext) }, null);
            Assert.NotNull(clear);
            if (failText)
                Assert.IsType<COMException>(Assert.Throws<System.Reflection.TargetInvocationException>(() => clear.Invoke(writer, new object[] { cell, context })).InnerException);
            else clear.Invoke(writer, new object[] { cell, context });
            Assert.Equal(new[] { 3, 2 }, deleted);
            Assert.Equal(1, clears);
            if (context != null)
            {
                bool rebuilt = false;
                context.GetOrCreateFloatingShapeIndex(() =>
                {
                    rebuilt = true;
                    return FloatingShapeIndex.Create(new FloatingShapeAnchor[0]);
                });
                Assert.True(rebuilt);
            }
        }

        private static T Proxy<T>(Func<System.Reflection.MethodInfo, object[], object> handler) where T : class
        {
            var proxy = System.Reflection.DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)proxy).Handler = handler;
            return proxy;
        }

        [Theory]
        [InlineData(-1f)]
        [InlineData(40f)]
        public void Successful_insert_preserves_proportions_and_fast_release(float minimumHeight)
        {
            string file = System.IO.Path.GetTempFileName();
            try
            {
                System.IO.File.WriteAllBytes(file, new byte[] { 1 });
                var host = new PictureHost(100, 50);
                var range = System.Reflection.DispatchProxy.Create<Microsoft.Office.Interop.Word.Range, TableSelectionReaderTests.ReadOnlyWordProxy>();
                var shapes = System.Reflection.DispatchProxy.Create<InlineShapes, TableSelectionReaderTests.ReadOnlyWordProxy>();
                var deleted = new List<int>();
                ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)shapes).Handler = (method, args) =>
                {
                    if (method.Name == "get_Count") return 2;
                    Assert.Equal("get_Item", method.Name);
                    int index = (int)args[0];
                    var oldPicture = System.Reflection.DispatchProxy.Create<InlineShape, TableSelectionReaderTests.ReadOnlyWordProxy>();
                    ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)oldPicture).Handler = (deleteMethod, deleteArgs) =>
                    {
                        Assert.Equal("Delete", deleteMethod.Name);
                        Assert.Equal(0, host.Attempts);
                        deleted.Add(index);
                        if (index == 2) throw new COMException("old picture delete failed");
                        return null;
                    };
                    return oldPicture;
                };
                int clears = 0;
                ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)range).Handler = (method, args) =>
                {
                    if (method.Name == "get_InlineShapes") return shapes;
                    if (method.Name == "get_Start") return 10;
                    if (method.Name == "get_End") return 20;
                    Assert.Equal("set_Text", method.Name);
                    Assert.Equal("", args[0]);
                    clears++;
                    return null;
                };
                int widthReads = 0, heightReads = 0;
                var cell = System.Reflection.DispatchProxy.Create<Cell, TableSelectionReaderTests.ReadOnlyWordProxy>();
                ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)cell).Handler = (method, args) =>
                {
                    if (method.Name == "get_RowIndex" || method.Name == "get_ColumnIndex") return 1;
                    if (method.Name == "get_Width") { widthReads++; return 56f; }
                    if (method.Name == "get_Height") { heightReads++; return 106f; }
                    Assert.Equal("get_Range", method.Name);
                    return range;
                };
                var context = new ImageInsertionBatchContext();
                context.GetOrCreateFloatingShapeIndex(() => FloatingShapeIndex.Create(new FloatingShapeAnchor[0]));
                var writer = new WordImageCellWriter(host);
                Assert.True(writer.InsertImageFast(cell, file, out var error, minimumHeight, context), error);
                Assert.Equal(1, widthReads);
                Assert.Equal(1, heightReads);
                var expectedWrites = new List<string> { "lock:-1", "width:50" };
                Assert.Equal(expectedWrites, host.Writes);
                Assert.Equal(50f, host.Width);
                Assert.Equal(25f, host.Height);
                Assert.Equal(1, host.Releases);
                Assert.Equal(1, clears);
                Assert.Equal(new[] { 2, 1 }, deleted);
                bool rebuiltIndex = false;
                context.GetOrCreateFloatingShapeIndex(() =>
                {
                    rebuiltIndex = true;
                    return FloatingShapeIndex.Create(new FloatingShapeAnchor[0]);
                });
                Assert.True(rebuiltIndex);
            }
            finally { System.IO.File.Delete(file); }
        }

        [Theory]
        [InlineData(unchecked((int)0x80010001))]
        [InlineData(unchecked((int)0x8001010A))]
        public void Busy_com_retries_at_most_three_times_with_backoff(int hresult)
        {
            var host = new PictureHost { FailuresRemaining = 2, Failure = new COMException("busy", hresult) };
            var writer = new WordImageCellWriter(host);
            Assert.Same(host.Picture, writer.TryAddPictureWithRetry(null, "image.png", out _));
            Assert.Equal(3, host.Attempts);
            Assert.Equal(new[] { 200, 400 }, host.Delays);
            Assert.Equal(2, host.Pumps);
        }

        [Fact]
        public void Retry_diagnostics_separate_api_attempts_from_waits()
        {
            var host = new PictureHost { FailuresRemaining = 2, Failure = new COMException("busy", unchecked((int)0x8001010A)) };
            var writer = new WordImageCellWriter(host);
            var diagnostics = new InsertionPerformanceDiagnostics();
            Assert.Same(host.Picture, writer.TryAddPictureWithRetry(null, "image.png", out _, diagnostics: diagnostics));
            Assert.Equal(3, diagnostics.GetCount("detail.add_picture_api"));
            Assert.Equal(2, diagnostics.GetCount("detail.retry_wait"));
        }

        [Fact]
        public void Busy_com_exhaustion_returns_failure_without_a_fourth_attempt()
        {
            var host = new PictureHost { FailuresRemaining = 4, Failure = new COMException("busy", unchecked((int)0x8001010A)) };
            Assert.Null(new WordImageCellWriter(host).TryAddPictureWithRetry(null, "image.png", out var error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(3, host.Attempts);
            Assert.Equal(new[] { 200, 400 }, host.Delays);
        }

        [Theory]
        [InlineData(0f, 10f)]
        [InlineData(10f, 0f)]
        [InlineData(-1f, 10f)]
        public void Invalid_picture_dimensions_delete_the_inserted_shape(float width, float height)
        {
            var host = new PictureHost(width, height);
            Assert.Null(new WordImageCellWriter(host).TryAddPictureWithRetry(null, "image.png", out var error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(1, host.Attempts);
            Assert.Equal(1, host.Deletes);
            Assert.Empty(host.Delays);
        }

        [Fact]
        public void Invalid_picture_delete_failure_does_not_report_success()
        {
            var host = new PictureHost(0, 10) { FailDelete = true };
            Assert.Null(new WordImageCellWriter(host).TryAddPictureWithRetry(null, "image.png", out var error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(1, host.Deletes);
        }

        [Fact]
        public void Nonretryable_com_failure_stops_after_one_attempt()
        {
            var host = new PictureHost { FailuresRemaining = 3, Failure = new COMException("failed", unchecked((int)0x80004005)) };
            Assert.Null(new WordImageCellWriter(host).TryAddPictureWithRetry(null, "image.png", out var error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(1, host.Attempts);
            Assert.Empty(host.Delays);
        }

        [Fact]
        public void File_failure_stops_after_one_attempt()
        {
            var host = new PictureHost { FailuresRemaining = 3, Failure = new System.IO.FileNotFoundException() };
            Assert.Null(new WordImageCellWriter(host).TryAddPictureWithRetry(null, "missing.png", out var error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(1, host.Attempts);
            Assert.Empty(host.Delays);
        }

        [Fact]
        public void Missing_cell_is_rejected_before_insertion()
        {
            var host = new PictureHost();
            Assert.False(new WordImageCellWriter(host).InsertImageFast(null, "image.png", out var error, -1, null));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(0, host.Attempts);
        }

        [Fact]
        public void Picture_receiver_read_failure_does_not_mark_or_insert()
        {
            var host = new PictureHost();
            int marks = 0;
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) => throw new COMException("receiver unreadable"));
            Assert.Null(new WordImageCellWriter(host).TryAddPictureWithRetry(range, "image.png", out _, () => marks++));
            Assert.Equal(0, marks);
            Assert.Equal(0, host.Attempts);
        }

        [Fact]
        public void Picture_insertion_marks_immediately_before_host_mutation()
        {
            var host = new PictureHost();
            var inline = Proxy<InlineShapes>((method, args) => 0);
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) => inline);
            int marks = 0;
            Assert.Same(host.Picture, new WordImageCellWriter(host).TryAddPictureWithRetry(range, "image.png", out _, () =>
            {
                Assert.Equal(0, host.Attempts);
                marks++;
            }));
            Assert.Equal(1, marks);
            Assert.Equal(1, host.Attempts);
        }

        [Theory]
        [InlineData("\r\a", 0)]
        [InlineData("old text\r\a", 1)]
        public void Context_overwrite_marks_only_nonempty_text(string text, int expectedMarks)
        {
            int marks = 0, clears = 0;
            var inline = Proxy<InlineShapes>((method, args) => 0);
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
            {
                if (method.Name == "get_InlineShapes") return inline;
                if (method.Name == "get_Text") return text;
                if (method.Name == "get_Start") return 10;
                if (method.Name == "get_End") return 20;
                Assert.Equal("set_Text", method.Name);
                Assert.Equal(1, marks);
                clears++;
                return null;
            });
            var cell = Proxy<Cell>((method, args) => range);
            var context = new ImageInsertionBatchContext { BeforeMutation = () => marks++ };
            context.GetOrCreateFloatingShapeIndex(() => FloatingShapeIndex.Create(new FloatingShapeAnchor[0]));
            var clear = typeof(WordImageCellWriter).GetMethod("ClearCellContentForOverwrite",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance,
                null, new[] { typeof(Cell), typeof(ImageInsertionBatchContext) }, null);
            clear.Invoke(new WordImageCellWriter(new PictureHost()), new object[] { cell, context });
            Assert.Equal(expectedMarks, marks);
            Assert.Equal(expectedMarks, clears);
        }

        private sealed class PictureHost : IImagePictureInsertionHost
        {
            internal int Attempts;
            internal int FailuresRemaining;
            internal Exception Failure;
            internal int Pumps;
            internal int Deletes;
            internal bool FailDelete;
            internal float Width;
            internal float Height;
            internal int Releases;
            internal Shapes FloatingShapes;
            private int _aspectRatio;
            internal readonly List<string> Writes = new List<string>();
            internal readonly List<int> Delays = new List<int>();
            internal InlineShape Picture { get; }

            internal PictureHost(float width = 10, float height = 10)
            {
                Width = width;
                Height = height;
                Picture = System.Reflection.DispatchProxy.Create<InlineShape, TableSelectionReaderTests.ReadOnlyWordProxy>();
                ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)Picture).Handler = (method, args) =>
                {
                    if (method.Name == "get_Width") return Width;
                    if (method.Name == "get_Height") return Height;
                    if (method.Name == "set_Width")
                    {
                        float next = (float)args[0];
                        if (_aspectRatio == -1) Height *= next / Width;
                        Width = next;
                        Writes.Add("width:" + next.ToString(System.Globalization.CultureInfo.InvariantCulture));
                        return null;
                    }
                    if (method.Name == "set_Height")
                    {
                        float next = (float)args[0];
                        if (_aspectRatio == -1) Width *= next / Height;
                        Height = next;
                        Writes.Add("height:" + next.ToString(System.Globalization.CultureInfo.InvariantCulture));
                        return null;
                    }
                    Assert.Equal("Delete", method.Name);
                    Deletes++;
                    if (FailDelete) throw new COMException("delete failed");
                    return null;
                };
            }
            public InlineShape AddPicture(Microsoft.Office.Interop.Word.Range range, string path)
            {
                Attempts++;
                if (FailuresRemaining-- > 0) throw Failure;
                return Picture;
            }
            public void Delay(int milliseconds) => Delays.Add(milliseconds);
            public void PumpMessages() => Pumps++;
            public void SetAspectRatio(InlineShape picture, int value)
            {
                Assert.Same(Picture, picture);
                _aspectRatio = value;
                Writes.Add("lock:" + value);
            }
            public void ReleasePicture(InlineShape picture)
            {
                Assert.Same(Picture, picture);
                Releases++;
            }
            public Shapes GetFloatingShapes(Microsoft.Office.Interop.Word.Range range) => FloatingShapes;
        }
    }
}
