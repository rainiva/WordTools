using Word = Microsoft.Office.Interop.Word;

namespace WordTools
{
    public partial class ThisAddIn
    {
        private Word.Application application;

        internal Word.Application Application
        {
            get
            {
                return application;
            }
            set
            {
                application = value;
            }
        }
    }

}
