using System;
using System.Collections.Generic;
using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services
{
    internal enum PlannedImageExecutionState { Pending, Succeeded, Failed, CancelledBeforeAttempt }

    /// <summary>Operation-local state keyed by the actual plan object, never by pre-existing cell contents.</summary>
    internal sealed class BatchInsertImageExecution
    {
        private readonly Dictionary<PlannedImagePlacement, PlannedImageExecutionState> _states =
            new Dictionary<PlannedImagePlacement, PlannedImageExecutionState>();

        internal void Initialize(BatchInsertPlan plan)
        {
            _states.Clear();
            foreach (var image in plan.Images) _states.Add(image, PlannedImageExecutionState.Pending);
        }

        internal PlannedImageExecutionState GetState(PlannedImagePlacement image) => _states[image];

        internal void Complete(PlannedImagePlacement image, bool succeeded)
        {
            if (_states[image] != PlannedImageExecutionState.Pending)
                throw new InvalidOperationException("Image target was already completed.");
            _states[image] = succeeded ? PlannedImageExecutionState.Succeeded : PlannedImageExecutionState.Failed;
        }

        internal void CancelPending()
        {
            foreach (var image in new List<PlannedImagePlacement>(_states.Keys))
                if (_states[image] == PlannedImageExecutionState.Pending)
                    _states[image] = PlannedImageExecutionState.CancelledBeforeAttempt;
        }

        internal bool ShouldWriteDescription(int row, int column)
        {
            foreach (var pair in _states)
                if (pair.Key.RowIndex + 1 == row && pair.Key.ColumnIndex == column)
                    return pair.Value == PlannedImageExecutionState.Succeeded;
            return false;
        }

        internal bool IsRowFullyAttempted(int row)
        {
            bool found = false;
            foreach (var pair in _states)
            {
                if (pair.Key.RowIndex != row) continue;
                found = true;
                if (pair.Value == PlannedImageExecutionState.Pending
                    || pair.Value == PlannedImageExecutionState.CancelledBeforeAttempt) return false;
            }
            return found;
        }
    }
}
