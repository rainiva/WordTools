using System.Runtime.InteropServices;
using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    /// <summary>真实交互路径的 ESC 物理键状态适配器。</summary>
    public sealed class PhysicalEscapeCancellationSignal : ICancellationSignal
    {
        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        private const int VK_ESCAPE = 0x1B;

        public bool IsCancellationRequested => (GetAsyncKeyState(VK_ESCAPE) & 0x8000) != 0;
    }
}
