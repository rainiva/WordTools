using System;
using System.Collections.Generic;
using WordTools.Services.Tables;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// <see cref="IBatchInsertPlanPreparationSource"/> 的唯一 COM 实现。
    ///
    /// 只读取计划判定需要的行（目标行，以及接续需要描述时的描述行），
    /// 不遍历整表、不做任何写入；读取失败返回明确错误而不是猜测。
    ///
    /// 该类型依赖 Office interop 与表格服务，因此单独成文件，
    /// 不进入纯策略测试工程（测试注入自己的只读替身）。
    /// </summary>
    internal sealed class WordBatchInsertPlanPreparationSource : IBatchInsertPlanPreparationSource
    {
        private readonly BatchInsertTarget _target;

        internal WordBatchInsertPlanPreparationSource(BatchInsertTarget target)
        {
            _target = target ?? throw new ArgumentNullException(nameof(target));
        }

        public bool TryRead(
            BatchInsertTargetIdentity target,
            BatchInsertOptions options,
            out BatchInsertPreparationSnapshot snapshot,
            out string error)
        {
            snapshot = null;
            error = null;

            if (_target.Table == null)
            {
                error = "目标表格不可用，未做任何修改。";
                return false;
            }

            try
            {
                var table = _target.Table;
                var targetRowIndex = target != null ? target.RowIndex : _target.RowIndex;
                var descriptionRowIndex = targetRowIndex + 1;
                var lastRowIndex = options.ContinueFromCursor && options.NeedDescription
                    ? descriptionRowIndex
                    : targetRowIndex;

                // 列形判定：模板行就是本次的起始图片行。
                // 接续时它是光标所在图片行，普通模式时它是计划起始图片行——两者都是 targetRowIndex。
                //
                // 「读取失败」与「读取成功但列形不可确定」必须分开：前者 TryRead=false；
                // 后者保留 Undetermined 快照并继续构造准备快照（TryRead=true），
                // 由策略层 ResolveColumnAction 统一判成 RejectUndetermined——
                // 拒绝路径的审计结论才能写出真实原因，而不是退化成读取错误。
                TableColumnShapeSnapshot columnShape;
                string shapeError;
                var capture = TableColumnShapeService.CaptureRowShape(
                    table, targetRowIndex, options.ImagesPerRow, out columnShape, out shapeError);
                if (capture == TableRowShapeCapture.ReadFailed)
                {
                    error = shapeError;
                    return false;
                }

                var rows = new List<TableRowSnapshot>(lastRowIndex);
                for (var rowIndex = 1; rowIndex <= lastRowIndex; rowIndex++)
                {
                    var isTargetRow = rowIndex == targetRowIndex;
                    var isDescriptionRow = options.ContinueFromCursor
                        && options.NeedDescription
                        && rowIndex == descriptionRowIndex;

                    // 计划器按行号索引快照，因此未读取的行用 null 占位，而不是压缩数组。
                    rows.Add(isTargetRow || isDescriptionRow
                        ? TableCellInspector.Inspect(table, rowIndex, options.ImagesPerRow)
                        : null);
                }

                snapshot = new BatchInsertPreparationSnapshot(
                    rows,
                    columnShape,
                    TableSelectionReader.IsTableFixedColumnWidth(table));
                return true;
            }
            catch (Exception ex)
            {
                error = "无法读取目标行状态，已停止且未做任何修改：" + ex.Message;
                return false;
            }
        }
    }
}
