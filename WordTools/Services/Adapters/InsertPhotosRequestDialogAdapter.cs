using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
using WordTools.Forms;
using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    public sealed class InsertPhotosRequestDialogAdapter : IInsertPhotosRequestDialog
    {
        public InsertPhotosRequest Show(Word.Application application, INotificationService notification)
        {
            using (var form = new InsertPhotosForm(application, notification))
            {
                return form.ShowDialog() == DialogResult.OK ? form.PendingRequest : null;
            }
        }
    }
}
