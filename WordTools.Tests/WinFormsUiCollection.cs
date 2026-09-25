using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 会真实 <c>Show()</c> 顶层窗体的测试必须串行执行。
    ///
    /// 已发生的真实抖动：<see cref="BatchInsertRiskConfirmationDialogLayoutTests"/> 断言
    /// 「窗口保持前台 3 秒后主按钮可用」，而 <see cref="InsertPhotosFormLayoutTests"/>
    /// 也会显示自己的顶层窗体。xUnit 默认按测试类并行，两者在不同线程同时抢前台激活，
    /// 确认框会在倒计时中途收到失焦（Timer 停表、且不再有新的 Activated），
    /// 于是同一次全量运行里 FocusedTime 随机停在 0~2 秒，同一用例单独跑却必然通过。
    ///
    /// 这是测试宿主造成的假失败，不是产品缺陷：生产里同时只存在一个这样的窗口。
    /// 因此用集合串行化隔离，而不是放宽「累计前台 3 秒」这条产品判据
    /// （那正是用户看到的「卡在请阅读以上说明」缺陷）。
    ///
    /// 第二条并列理由：本集合也是「共享进程级状态」的串行域。门闩类环境变量
    /// （<c>WORDTOOLS_UI_AUTOMATION</c> 等，见 <see cref="InsertPhotosAutomationGateTests"/>）是进程共享、
    /// 非线程隔离的；并行集合在 finally 里清零门闩，会让窗体入口落回真实模态对话框并把整次运行挂死。
    /// 凡读写进程级 env/config 的测试都必须加入本集合，而不是各自 <c>Thread.Sleep</c> 或放宽判据。
    /// </summary>
    [CollectionDefinition(Name, DisableParallelization = true)]
    public sealed class WinFormsUiCollection
    {
        /// <summary>集合名称；窗体测试用 <c>[Collection(WinFormsUiCollection.Name)]</c> 加入。</summary>
        public const string Name = "WinForms UI";
    }
}
