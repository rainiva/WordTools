using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图公共门面，保持既有入口并委托给执行器。
    /// </summary>
    public class ProgressService
    {
        private readonly BatchInsertExecutor _executor;

        public ProgressService(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService)
        {
            _executor = new BatchInsertExecutor(
                appContext,
                progressReporter,
                failureDetailsPresenter,
                notificationService);
        }

        public void InsertPhotosWithProgress(
            string folderPath,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool includeRootImages,
            bool includeSubFolderImages,
            bool needAutoNumbering,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            _executor.InsertPhotosWithProgress(
                folderPath,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                includeRootImages,
                includeSubFolderImages,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
        }

        public void InsertSelectedPhotosWithProgress(
            string[] files,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool needAutoNumbering,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            _executor.InsertSelectedPhotosWithProgress(
                files,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
        }
    }
}
