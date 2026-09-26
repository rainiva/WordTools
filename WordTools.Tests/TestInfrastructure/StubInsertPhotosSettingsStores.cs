using System;
using WordTools.Services.Settings;

namespace WordTools.Tests.TestInfrastructure
{
    /// <summary>
    /// 用户作用域内存桩：供窗体入口测试与 presenter 特征测试共用，绝不触碰真实 HKCU。
    /// <see cref="SaveFailure"/> 非空时 <see cref="Save"/> 原样抛出，用于驱动「写入失败必须显式反馈」路径。
    /// </summary>
    public sealed class StubInsertPhotosUserSettingsStore : IInsertPhotosUserSettingsStore
    {
        public InsertPhotosUserSettings Value { get; set; } = new InsertPhotosUserSettings();

        public Exception SaveFailure { get; set; }

        public int SaveCount { get; private set; }

        public InsertPhotosUserSettings Load() => Value;

        public void Save(InsertPhotosUserSettings value)
        {
            if (SaveFailure != null)
            {
                throw SaveFailure;
            }

            // 与注册表 store 同语义：读-合并-写同一个实例，Save 即落盘。
            Value = value;
            SaveCount++;
        }
    }

    /// <summary>文档作用域内存桩：默认全部键缺失（<c>null</c>），即「本文档未覆盖任何设置」。</summary>
    public sealed class StubInsertPhotosDocumentSettingsStore : IInsertPhotosDocumentSettingsStore
    {
        public InsertPhotosDocumentSettings Value { get; set; } = new InsertPhotosDocumentSettings();

        public int SaveCount { get; private set; }

        public InsertPhotosDocumentSettings Load(object document) => Value;

        public void Save(object document, InsertPhotosDocumentSettings value)
        {
            Value = value;
            SaveCount++;
        }
    }

    /// <summary>会话作用域内存桩：默认每行 2 张；<see cref="LastSaved"/> 供断言「写了什么」。</summary>
    public sealed class StubInsertPhotosSessionSettingsStore : IInsertPhotosSessionSettingsStore
    {
        public InsertPhotosSessionSettings Value { get; set; } = new InsertPhotosSessionSettings
        {
            ImagesPerRow = 2,
        };

        public Exception SaveFailure { get; set; }

        public InsertPhotosSessionSettings LastSaved { get; private set; }

        public InsertPhotosSessionSettings Load() => Value;

        public void Save(InsertPhotosSessionSettings value)
        {
            if (SaveFailure != null)
            {
                throw SaveFailure;
            }

            LastSaved = value;
            Value = value;
        }
    }
}
