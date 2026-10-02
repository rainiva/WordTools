using System;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Settings;
using Xunit;

namespace WordTools.Tests
{
    public class WordDocumentSettingsReadOnlyTests
    {
        public class DocumentProxy : DispatchProxy
        {
            public int PropertyReads;
            public bool FailReadOnlyRead;

            protected override object Invoke(MethodInfo method, object[] arguments)
            {
                if (method.Name == "get_ReadOnly")
                {
                    if (FailReadOnlyRead) throw new COMException("read-only state unavailable");
                    return true;
                }
                if (method.Name == "get_CustomDocumentProperties")
                {
                    PropertyReads++;
                    throw new InvalidOperationException("Property access must not precede the read-only guard.");
                }
                throw new NotSupportedException(method.Name);
            }
        }

        [Fact]
        public void ReadOnly_document_is_rejected_before_custom_property_access()
        {
            var document = DispatchProxy.Create<Document, DocumentProxy>();
            var proxy = (DocumentProxy)(object)document;
            var store = new WordDocumentInsertPhotosSettingsStore();

            var error = Assert.Throws<SettingsWriteException>(() => store.Save(document, new InsertPhotosDocumentSettings()));

            Assert.Equal("document", error.Scope);
            Assert.Equal("ReadOnly", error.Key);
            Assert.IsType<InvalidOperationException>(error.InnerException);
            Assert.Equal(0, proxy.PropertyReads);
        }

        [Fact]
        public void ReadOnly_state_read_failure_is_structured_before_property_write()
        {
            var document = DispatchProxy.Create<Document, DocumentProxy>();
            var proxy = (DocumentProxy)(object)document;
            proxy.FailReadOnlyRead = true;
            var store = new WordDocumentInsertPhotosSettingsStore();

            var error = Assert.Throws<SettingsWriteException>(() => store.Save(document, new InsertPhotosDocumentSettings()));

            Assert.Equal("document", error.Scope);
            Assert.Equal("ReadOnly", error.Key);
            Assert.IsType<COMException>(error.InnerException);
            Assert.Equal(0, proxy.PropertyReads);
        }
    }
}
