using System;
using System.Runtime.CompilerServices;
using System.Threading;

namespace WordTools.Services
{
    /// <summary>
    /// 同一宿主只允许一个文档变更操作。DoEvents 可同步重入 Ribbon/COM 入口，
    /// 嵌套操作不得创建第二个 Undo 所有者或覆盖全局性能状态。
    /// 弱键不延长 Word RCW 生命周期；这不是跨进程锁，也不阻止其他宿主独立操作。
    /// </summary>
    internal static class WordOperationGate
    {
        private sealed class State { internal int Active; }
        private static readonly ConditionalWeakTable<object, State> Hosts = new ConditionalWeakTable<object, State>();

        internal static IDisposable TryEnter(object host)
        {
            if (host == null) throw new ArgumentNullException(nameof(host));
            var state = Hosts.GetValue(host, _ => new State());
            return Interlocked.CompareExchange(ref state.Active, 1, 0) == 0 ? new Scope(state) : null;
        }

        private sealed class Scope : IDisposable
        {
            private State _state;
            internal Scope(State state) { _state = state; }
            public void Dispose()
            {
                var state = Interlocked.Exchange(ref _state, null);
                if (state != null) Interlocked.Exchange(ref state.Active, 0);
            }
        }
    }
}
