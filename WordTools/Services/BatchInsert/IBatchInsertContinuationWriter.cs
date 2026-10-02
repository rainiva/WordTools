using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services.BatchInsert
{
    internal interface IBatchInsertContinuationWriter
    {
        bool Execute(BatchInsertContext context, BatchInsertPlan plan, out string error);
    }
}
