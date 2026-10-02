using System;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;

namespace WordTools.Services
{
    public sealed class EscapeKeyMonitor
    {
        private readonly IWordApplicationContext _appContext;
        private readonly ICancellationSignal _cancellationSignal;
        private bool _isCancelled;

        public EscapeKeyMonitor(IWordApplicationContext appContext)
            : this(appContext, new PhysicalEscapeCancellationSignal())
        {
        }

        internal EscapeKeyMonitor(
            IWordApplicationContext appContext,
            ICancellationSignal cancellationSignal)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
            _cancellationSignal = cancellationSignal ?? throw new ArgumentNullException(nameof(cancellationSignal));
        }

        public bool IsCancelled => _isCancelled;

        public bool IsEscapeKeyPressed()
        {
            return _cancellationSignal.IsCancellationRequested;
        }

        public bool ShouldCancel(IProgressReporter progressReporter)
        {
            if (_isCancelled) return true;

            if (progressReporter?.IsCancelled == true)
            {
                _isCancelled = true;
                return true;
            }

            if (IsEscapeKeyPressed())
            {
                _isCancelled = true;
                _appContext.SetStatusBar("检测到 ESC 键，正在取消操作...");
                _appContext.DoEvents();
                return true;
            }

            return false;
        }

        public void Reset()
        {
            _isCancelled = false;
        }

        public void Cancel()
        {
            _isCancelled = true;
        }
    }
}
