using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;
using Xunit;
using WordRange = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Tests;

public class BatchInsertMutationCallbackTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Cleanup_marks_only_a_real_remove_after_all_required_reads(bool hasList)
    {
        var events = new List<string>();
        bool removed = false;
        var list = Proxy<ListFormat>((method, args) => method switch
        {
            "get_ListType" => hasList && !removed ? WdListType.wdListSimpleNumbering : WdListType.wdListNoNumbering,
            "RemoveNumbers" => Remove(),
            _ => throw new InvalidOperationException(method)
        });
        object Remove() { events.Add("remove"); removed = true; return null; }
        WordRange range = null;
        range = Proxy<WordRange>((method, args) => method switch
        {
            "get_Duplicate" => range, "get_Start" => 10, "get_End" => 20,
            "SetRange" => null, "get_ListFormat" => list,
            _ => throw new InvalidOperationException(method)
        });
        var cell = Proxy<Cell>((method, args) => method == "get_Range" ? range : throw new InvalidOperationException(method));
        var target = typeof(NumberingClearService).GetMethod("TryRemoveListNumberingFromCell", BindingFlags.Static | BindingFlags.NonPublic);
        object[] arguments = target.GetParameters().Length == 2
            ? new object[] { cell, null }
            : new object[] { cell, null, (Action)(() => events.Add("mark")) };
        Assert.True((bool)target.Invoke(null, arguments));
        Assert.Equal(hasList ? new[] { "mark", "remove" } : Array.Empty<string>(), events);
    }

    [Fact]
    public void Cleanup_failed_receiver_read_never_marks_a_write()
    {
        int marks = 0;
        var cell = Proxy<Cell>((method, args) => throw new InvalidOperationException("receiver unreadable"));
        var target = typeof(NumberingClearService).GetMethod("TryRemoveListNumberingFromCell", BindingFlags.Static | BindingFlags.NonPublic);
        object[] arguments = target.GetParameters().Length == 2 ? new object[] { cell, null }
            : new object[] { cell, null, (Action)(() => marks++) };
        Assert.False((bool)target.Invoke(null, arguments));
        Assert.Equal(0, marks);
    }

    private static T Proxy<T>(Func<string, object[], object> handler) where T : class
    {
        var value = DispatchProxy.Create<T, MutationProxy>();
        ((MutationProxy)(object)value).Handler = (method, args) => handler(method.Name, args);
        return value;
    }

    public class MutationProxy : DispatchProxy
    {
        internal Func<MethodInfo, object[], object> Handler;
        protected override object Invoke(MethodInfo method, object[] args) => Handler(method, args);
    }
}
