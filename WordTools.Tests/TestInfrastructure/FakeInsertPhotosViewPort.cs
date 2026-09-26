using System;
using System.Collections.Generic;
using WordTools.Services;

namespace WordTools.Tests.TestInfrastructure
{
    /// <summary>
    /// <see cref="IInsertPhotosViewPort"/> 的窄视图假实现：只记录，不弹任何真实对话框、不碰控件。
    /// 校验失败与写失败都要留痕——「静默返回」正是 presenter 侧用例要排除的路径。
    /// 必须 internal：合同可见的状态/目标类型都是生产程序集的 internal，public 成员会触发可访问性不一致。
    /// </summary>
    internal sealed class FakeInsertPhotosViewPort : IInsertPhotosViewPort
    {
        public InsertPhotosFormState State { get; set; } = new InsertPhotosFormState();

        public readonly List<InsertPhotosFormState> Rendered = new List<InsertPhotosFormState>();
        public readonly List<string> ValidationMessages = new List<string>();
        public readonly List<InsertPhotosValidationTarget> FocusTargets = new List<InsertPhotosValidationTarget>();
        public readonly List<string> SaveFailures = new List<string>();
        public readonly List<string> OperationFailures = new List<string>();
        public readonly List<InsertPhotosRequest> Requests = new List<InsertPhotosRequest>();
        public readonly List<string> PickFolderInitialPaths = new List<string>();

        public int AcceptCount { get; private set; }

        public string FolderToReturn { get; set; }

        public string[] FilesToReturn { get; set; }

        public Exception CaptureFailure { get; set; }

        public InsertPhotosFormState CaptureState()
        {
            if (CaptureFailure != null)
            {
                throw CaptureFailure;
            }

            return State;
        }

        public void Render(InsertPhotosFormState state)
        {
            Rendered.Add(state);
            State = state;
        }

        public void ShowValidationError(string message, InsertPhotosValidationTarget focusTarget)
        {
            ValidationMessages.Add(message);
            FocusTargets.Add(focusTarget);
        }

        public void ShowSaveFailure(string message) => SaveFailures.Add(message);

        public void ShowOperationFailure(string message) => OperationFailures.Add(message);

        public void SetPendingRequest(InsertPhotosRequest request) => Requests.Add(request);

        public string PickFolder(string initialPath)
        {
            PickFolderInitialPaths.Add(initialPath);
            return FolderToReturn ?? string.Empty;
        }

        public string[] PickImageFiles(string initialPath) => FilesToReturn;

        public void AcceptAndClose() => AcceptCount++;
    }
}
