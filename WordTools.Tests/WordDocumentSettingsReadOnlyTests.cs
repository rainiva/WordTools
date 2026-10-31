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
            public bool IsReadOnly = true;
            public PropertyCollection Properties;

            protected override object Invoke(MethodInfo method, object[] arguments)
            {
                if (method.Name == "get_ReadOnly")
                {
                    if (FailReadOnlyRead) throw new COMException("read-only state unavailable");
                    return IsReadOnly;
                }
                if (method.Name == "get_CustomDocumentProperties")
                {
                    PropertyReads++;
                    if (Properties != null) return Properties;
                    throw new InvalidOperationException("Property access must not precede the read-only guard.");
                }
                throw new NotSupportedException(method.Name);
            }
        }

        public sealed class PropertyValue
        {
            public string Name { get; set; }
            public object Value { get; set; }
        }

        public sealed class PropertyCollection
        {
            private readonly System.Collections.Generic.List<PropertyValue> _values = new System.Collections.Generic.List<PropertyValue>();
            public int Count => _values.Count;
            public PropertyValue Item(int index) => _values[index - 1];
            public void Add(string name, bool linked, int type, object value)
                => _values.Add(new PropertyValue { Name = name, Value = value });
        }

        [Theory]
        [InlineData("0", "1", 0, 1)]
        [InlineData("2", "0", 2, 0)]
        public void Document_folder_options_parse_persisted_values(string depth, string title, int expectedDepth, int expectedTitle)
        {
            var document = DispatchProxy.Create<Document, DocumentProxy>();
            var proxy = (DocumentProxy)(object)document;
            proxy.Properties = new PropertyCollection();
            proxy.Properties.Add("FolderMaxDepth", false, 4, depth);
            proxy.Properties.Add("FolderTitleFormat", false, 4, title);
            var loaded = new WordDocumentInsertPhotosSettingsStore().Load(document);
            Assert.Equal(expectedDepth, loaded.FolderMaxDepth);
            Assert.Equal((WordTools.Services.FolderTitleFormat)expectedTitle, loaded.FolderTitleFormat);
        }

        [Theory]
        [InlineData("4", "9")]
        [InlineData("-1", "invalid")]
        [InlineData("", "")]
        [InlineData(null, null)]
        public void Invalid_or_missing_document_folder_options_resolve_with_key_default_sources(string depth, string title)
        {
            var document = DispatchProxy.Create<Document, DocumentProxy>();
            var proxy = (DocumentProxy)(object)document;
            proxy.Properties = new PropertyCollection();
            if (depth != null) proxy.Properties.Add("FolderMaxDepth", false, 4, depth);
            if (title != null) proxy.Properties.Add("FolderTitleFormat", false, 4, title);
            var loaded = new WordDocumentInsertPhotosSettingsStore().Load(document);
            Assert.Null(loaded.FolderMaxDepth);
            Assert.Null(loaded.FolderTitleFormat);
            var snapshot = InsertPhotosSettingsResolver.Resolve(true, loaded,
                new InsertPhotosUserSettings { FolderMaxDepth = 0, FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath },
                new InsertPhotosSessionSettings());
            Assert.Equal(1, snapshot.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.CurrentFolderName, snapshot.FolderTitleFormat);
            Assert.Equal(SettingSource.KeyDefault, snapshot.FolderMaxDepthSource);
            Assert.Equal(SettingSource.KeyDefault, snapshot.FolderTitleFormatSource);
        }

        [Fact]
        public void Document_folder_options_are_nullable_when_missing_and_round_trip_when_saved()
        {
            var document = DispatchProxy.Create<Document, DocumentProxy>();
            var proxy = (DocumentProxy)(object)document;
            proxy.IsReadOnly = false;
            proxy.Properties = new PropertyCollection();
            var store = new WordDocumentInsertPhotosSettingsStore();
            var missing = store.Load(document);
            Assert.Null(missing.FolderMaxDepth);
            Assert.Null(missing.FolderTitleFormat);
            store.Save(document, new InsertPhotosDocumentSettings
            {
                FolderMaxDepth = 3,
                FolderTitleFormat = WordTools.Services.FolderTitleFormat.RelativePath,
            });
            var loaded = store.Load(document);
            Assert.Equal(3, loaded.FolderMaxDepth);
            Assert.Equal(WordTools.Services.FolderTitleFormat.RelativePath, loaded.FolderTitleFormat);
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
