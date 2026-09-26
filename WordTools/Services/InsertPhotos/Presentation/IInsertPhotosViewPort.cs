namespace WordTools.Services
{
    /// <summary>
    /// 插图窗体的窄视图合同（V2 Task 9）：由应用层定义、窗体实现。
    /// 只暴露「读状态 / 写状态 / 反馈 / 弹模态选择器 / 提交并关闭」，
    /// 使 Services 不再依赖 <c>WordTools.Forms</c>，也让编排逻辑可在无界面下被测。
    ///
    /// 相对计划示例合同的偏离（已在迁移台账登记）：计划只有 4 个成员，无法表达
    /// 「校验失败要聚焦哪个输入框」「模态选择器由视图弹出」「提交后要关窗」三件事，
    /// 因此这里补 <paramref name="focusTarget"/>、两个 Pick 方法与 <see cref="AcceptAndClose"/>，
    /// 而不是把它们塞进窗体的事件处理器里继续累积职责。
    /// </summary>
    internal interface IInsertPhotosViewPort
    {
        /// <summary>读取用户当前在界面上选定的全部选项。</summary>
        InsertPhotosFormState CaptureState();

        /// <summary>把一份状态整体写回界面（含控件启用/收放的联动结算）。</summary>
        void Render(InsertPhotosFormState state);

        /// <summary>校验不通过：以提示语气反馈，并按需把焦点交回对应输入框。</summary>
        void ShowValidationError(string message, InsertPhotosValidationTarget focusTarget);

        /// <summary>设置保存失败（结构化错误汇总），不阻断本次提交。</summary>
        void ShowSaveFailure(string message);

        /// <summary>提交过程中出现未预期异常。</summary>
        void ShowOperationFailure(string message);

        /// <summary>暂存待执行的插图请求，由窗体在关闭后交给编排器。</summary>
        void SetPendingRequest(InsertPhotosRequest request);

        /// <summary>弹出文件夹选择器；取消时返回空串。</summary>
        string PickFolder(string initialPath);

        /// <summary>弹出图片多选对话框；取消时返回 null 或空数组。</summary>
        string[] PickImageFiles(string initialPath);

        /// <summary>接受输入并关闭窗体（真正的插入工作在窗体关闭后才延迟执行）。</summary>
        void AcceptAndClose();
    }
}
