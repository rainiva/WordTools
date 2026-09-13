using System;
using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    /// <summary>
    /// 批量插图公共门面；具体运行生命周期由协调器统一编排。
    /// </summary>
    public sealed class ProgressService
    {
        private readonly BatchInsertRunCoordinator _coordinator;

        public ProgressService(
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            IFailureDetailsPresenter failureDetailsPresenter,
            INotificationService notificationService)
        {
            _coordinator = new BatchInsertRunCoordinator(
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
            bool removeFilenameNumberPrefix,
            bool includeRootImages,
            bool includeSubFolderImages,
            bool needAutoNumbering,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            _coordinator.RunFolder(
                folderPath,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                removeFilenameNumberPrefix,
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
            bool removeFilenameNumberPrefix,
            bool needAutoNumbering,
            bool useNativeNumbering = false,
            int numberAlignment = 2,
            int numberPosition = 1)
        {
            _coordinator.RunSelected(
                files,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                removeFilenameNumberPrefix,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
        }
    }
}
