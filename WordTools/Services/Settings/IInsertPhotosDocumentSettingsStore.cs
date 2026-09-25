namespace WordTools.Services.Settings
{
    /// <summary>
    /// 文档自定义属性持久化端口（唯一写者：<see cref="WordDocumentInsertPhotosSettingsStore"/>）。
    /// <paramref name="document"/> 以 <c>object</c> 传递以保持本层与 Word COM 解耦；
    /// 仅实现内部把它当作 <c>Microsoft.Office.Interop.Word.Document</c> 使用。
    /// </summary>
    public interface IInsertPhotosDocumentSettingsStore
    {
        InsertPhotosDocumentSettings Load(object document);
        void Save(object document, InsertPhotosDocumentSettings value);
    }
}
