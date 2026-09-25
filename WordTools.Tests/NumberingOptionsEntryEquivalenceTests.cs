using System;
using System.Reflection;
using System.Runtime.ExceptionServices;
using WordTools.Forms;
using WordTools.Services;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 编号选项三入口等价测试（V2 Task 2 步骤 1）：同一输入下
    /// <see cref="InsertPhotosNumberingUiState"/>、自动化请求构建
    /// （<c>InsertPhotosAutomationGate.CreateRequestFromPreset</c>）与
    /// <see cref="BatchInsertOptions.Create"/> 必须得到与唯一决策点
    /// <see cref="NumberingOptionsPolicy.Normalize"/> 完全一致的
    /// alignment/position/归一结果；越界输入必须三方同样本征失败。
    /// 若任一入口绕过 policy 自带规则，本类的对应行必然转红（判别力见提交说明）。
    /// </summary>
    public sealed class NumberingOptionsEntryEquivalenceTests
    {
        // 覆盖：非原生 × 全部合法对齐 × 两位置、native+before、native+after（归一）。
        [Theory]
        [InlineData(false, 1, 1)]
        [InlineData(false, 2, 2)]
        [InlineData(false, 3, 1)]
        [InlineData(true, 1, 1)]
        [InlineData(true, 2, 2)]
        [InlineData(true, 3, 2)]
        public void All_entries_agree_with_policy_for_valid_inputs(
            bool useNativeNumbering, int numberAlignment, int numberPosition)
        {
            var expected = NumberingOptionsPolicy.Normalize(
                useNativeNumbering, numberAlignment, numberPosition);

            // 入口 1：UI 状态机 —— 有效位置与约束应用后的落位都必须等于 policy 输出。
            var uiState = new InsertPhotosNumberingUiState
            {
                AutoNumbering = true,
                UseNativeNumbering = useNativeNumbering,
                NumberAlignment = numberAlignment,
                NumberPosition = numberPosition,
            };
            Assert.Equal(expected.NumberPosition, uiState.EffectiveNumberPosition);
            uiState.ApplyNativeNumberingConstraints();
            Assert.Equal(expected.NumberPosition, uiState.NumberPosition);
            Assert.Equal(expected.NumberAlignment, uiState.NumberAlignment);

            // 入口 2：自动化请求构建 —— 请求编号字段必须等于 policy 输出。
            var request = BuildAutomationRequest(
                useNativeNumbering, numberAlignment, numberPosition);
            Assert.Equal(expected.NumberAlignment, request.NumberAlignment);
            Assert.Equal(expected.NumberPosition, request.NumberPosition);

            // 入口 3：BatchInsertOptions.Create —— 字段与归一标记都必须等于 policy 输出。
            var options = BatchInsertOptions.Create(
                2, false, -1f,
                needAutoNumbering: true,
                useNativeNumbering: useNativeNumbering,
                numberAlignment: numberAlignment,
                numberPosition: numberPosition);
            Assert.Equal(expected.NumberAlignment, options.NumberAlignment);
            Assert.Equal(expected.NumberPosition, options.NumberPosition);
            Assert.Equal(expected.WasNormalized, options.NumberingWasNormalized);

            // 三入口横向锁死：UI / 自动化 / 选项的最终 position 必须两两一致。
            Assert.Equal(options.NumberPosition, uiState.NumberPosition);
            Assert.Equal(options.NumberPosition, request.NumberPosition);
            Assert.Equal(options.NumberAlignment, request.NumberAlignment);
        }

        // 越界 alignment/position：三个入口都必须与 policy 一样显式抛错，禁止静默钳位。
        [Theory]
        [InlineData(false, 0, 1)]
        [InlineData(true, 4, 1)]
        [InlineData(false, -1, 2)]
        [InlineData(true, 0, 2)]
        [InlineData(false, 2, 0)]
        [InlineData(true, 2, 3)]
        [InlineData(false, 1, -2)]
        [InlineData(true, 3, 0)]
        public void All_entries_reject_out_of_range_inputs(
            bool useNativeNumbering, int numberAlignment, int numberPosition)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => NumberingOptionsPolicy.Normalize(
                    useNativeNumbering, numberAlignment, numberPosition));

            Assert.Throws<ArgumentOutOfRangeException>(() =>
            {
                var uiState = new InsertPhotosNumberingUiState
                {
                    AutoNumbering = true,
                    UseNativeNumbering = useNativeNumbering,
                    NumberAlignment = numberAlignment,
                    NumberPosition = numberPosition,
                };
                return uiState.EffectiveNumberPosition;
            });

            Assert.Throws<ArgumentOutOfRangeException>(() => BuildAutomationRequest(
                useNativeNumbering, numberAlignment, numberPosition));

            Assert.Throws<ArgumentOutOfRangeException>(() => BatchInsertOptions.Create(
                2, false, -1f,
                needAutoNumbering: true,
                useNativeNumbering: useNativeNumbering,
                numberAlignment: numberAlignment,
                numberPosition: numberPosition));
        }

        /// <summary>
        /// 自动化入口的纯逻辑段：TryBuildRequest 依赖 case_id 配置与磁盘文件、不适合脱机构造，
        /// 但其编号字段全部产自 CreateRequestFromPreset（policy 委托点），用反射直驱该段。
        /// 反射会把目标异常包进 TargetInvocationException，需还原原始异常类型再交给断言。
        /// </summary>
        private static InsertPhotosRequest BuildAutomationRequest(
            bool useNativeNumbering, int numberAlignment, int numberPosition)
        {
            var preset = new InsertPhotosAutomationFormPreset
            {
                NeedAutoNumbering = true,
                UseNativeNumbering = useNativeNumbering,
                NumberAlignment = numberAlignment,
                NumberPosition = numberPosition,
            };

            MethodInfo method = typeof(InsertPhotosAutomationGate).GetMethod(
                "CreateRequestFromPreset", BindingFlags.NonPublic | BindingFlags.Static);
            Assert.NotNull(method);

            try
            {
                return (InsertPhotosRequest)method.Invoke(null, new object[] { preset });
            }
            catch (TargetInvocationException ex) when (ex.InnerException != null)
            {
                ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
                throw; // 不可达：Throw 永不返回，仅为满足编译器返回值分析。
            }
        }
    }
}
