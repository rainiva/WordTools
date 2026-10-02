using Microsoft.Office.Interop.Word;
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Images
{
    internal interface IWordImageCellWriter
    {
        bool InsertImageFast(Cell cell, string path, out string errorMessage, float minHeightPoints, ImageInsertionBatchContext context);
    }

    internal interface IImagePictureInsertionHost
    {
        InlineShape AddPicture(Range range, string path);
        void Delay(int milliseconds);
        void PumpMessages();
        void SetAspectRatio(InlineShape picture, int value);
        void ReleasePicture(InlineShape picture);
        Shapes GetFloatingShapes(Range range);
    }

    internal sealed partial class WordImageCellWriter
    {
        private sealed class WordImagePictureInsertionHost : IImagePictureInsertionHost
        {
            public InlineShape AddPicture(Range range, string path)
                => range.InlineShapes.AddPicture(FileName: path, LinkToFile: false, SaveWithDocument: true);
            public void Delay(int milliseconds) => System.Threading.Thread.Sleep(milliseconds);
            public void PumpMessages() => System.Windows.Forms.Application.DoEvents();
            public void SetAspectRatio(InlineShape picture, int value) => ((dynamic)picture).LockAspectRatio = value;
            public void ReleasePicture(InlineShape picture) => System.Runtime.InteropServices.Marshal.ReleaseComObject(picture);
            public Shapes GetFloatingShapes(Range range) => range.Document.Shapes;
        }
    }
}
