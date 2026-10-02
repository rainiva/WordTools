using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Services.Abstractions
{
    public interface IInsertPhotosRequestDialog
    {
        InsertPhotosRequest Show(Word.Application application, INotificationService notification);
    }
}
