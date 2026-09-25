namespace WordTools.Services.Settings
{
    /// <summary>Word 会话级布局状态端口（唯一写者：<see cref="InsertPhotosSessionSettingsStore"/>）。不触碰注册表。</summary>
    public interface IInsertPhotosSessionSettingsStore
    {
        InsertPhotosSessionSettings Load();
        void Save(InsertPhotosSessionSettings value);
    }
}
