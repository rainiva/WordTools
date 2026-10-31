using System;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Interop
{
    /// <summary>文档身份按 COM 对象判断，名称及路径不能区分未保存或同名文档。</summary>
    internal static class WordDocumentIdentity
    {
        internal static bool IsSame(Word.Document expected, Word.Document actual)
        {
            if (ReferenceEquals(expected, actual)) return expected != null;
            if (expected == null || actual == null || !Marshal.IsComObject(expected) || !Marshal.IsComObject(actual)) return false;
            IntPtr left = IntPtr.Zero, right = IntPtr.Zero;
            try
            {
                left = Marshal.GetIUnknownForObject(expected);
                right = Marshal.GetIUnknownForObject(actual);
                return left == right;
            }
            finally
            {
                // GetIUnknownForObject 会增加引用；身份检查不拥有宿主文档的生命周期。
                if (left != IntPtr.Zero) Marshal.Release(left);
                if (right != IntPtr.Zero) Marshal.Release(right);
            }
        }
    }
}
