using System.Reflection;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingDefaultWidthTests
    {
        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Omitted_width_reads_all_columns_in_the_actual_table(int width)
        {
            var fixture = new PhotoNumberingComTests.PhotoTable(width);
            for (int column = 1; column <= width; column++)
            {
                fixture.Photo(1, column);
                fixture.Caption(2, column, width == 1 ? "seq" : "text", column);
            }
            var actual = TableNumberingService.CalculateNextSequenceNumber(fixture.Table, 3);
            Assert.Equal(width + 1, actual);
        }

        private static T Proxy<T>(Func<MethodInfo, object[], object> invoke) where T : class
        {
            var proxy = DispatchProxy.Create<T, WordProxy>();
            ((WordProxy)(object)proxy).Handler = invoke;
            return proxy;
        }

        public class WordProxy : DispatchProxy
        {
            public Func<MethodInfo, object[], object> Handler;
            protected override object Invoke(MethodInfo targetMethod, object[] args)
            {
                return Handler(targetMethod, args);
            }
        }
    }
}
