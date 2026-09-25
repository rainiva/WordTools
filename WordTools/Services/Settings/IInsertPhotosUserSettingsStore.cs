namespace WordTools.Services.Settings
{
    /// <summary>用户级插图默认值持久化端口（唯一写者：<see cref="RegistryInsertPhotosSettingsStore"/>）。</summary>
    public interface IInsertPhotosUserSettingsStore
    {
        InsertPhotosUserSettings Load();
        void Save(InsertPhotosUserSettings value);
    }
}
