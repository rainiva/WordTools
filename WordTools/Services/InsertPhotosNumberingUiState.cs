namespace WordTools.Services
{
    /// <summary>
    /// 插图窗体编号选项的纯逻辑状态机（便于单元测试）。
    /// </summary>
    public sealed class InsertPhotosNumberingUiState
    {
        public bool AutoNumbering { get; set; }
        public bool UseNativeNumbering { get; set; }
        public int NumberPosition { get; set; } = 1;

        public bool NativeNumberingEnabled => AutoNumbering;

        public bool NumberAlignmentEnabled => AutoNumbering;

        public bool NumberAfterDescEnabled => AutoNumbering && !UseNativeNumbering;

        public int EffectiveNumberPosition
        {
            get
            {
                if (AutoNumbering && UseNativeNumbering)
                {
                    return 1;
                }

                return NumberPosition == 2 ? 2 : 1;
            }
        }

        public void ApplyNativeNumberingConstraints()
        {
            if (AutoNumbering && UseNativeNumbering && NumberPosition == 2)
            {
                NumberPosition = 1;
            }
        }
    }
}
