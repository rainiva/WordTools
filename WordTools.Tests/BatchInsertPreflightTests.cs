using System;
using System.IO;
using System.Linq;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertPreflightTests
    {
        [Fact]
        public void Folder_request_preserves_root_then_natural_subfolder_groups()
        {
            string root = Path.Combine(Path.GetTempPath(), "wordtools-preflight-" + Guid.NewGuid().ToString("N"));
            string subB = Path.Combine(root, "sub-10");
            string subA = Path.Combine(root, "sub-2");
            Directory.CreateDirectory(subB);
            Directory.CreateDirectory(subA);

            try
            {
                File.WriteAllBytes(Path.Combine(root, "root-1.jpg"), new byte[] { 1 });
                File.WriteAllBytes(Path.Combine(subB, "b.jpg"), new byte[] { 1 });
                File.WriteAllBytes(Path.Combine(subA, "a.jpg"), new byte[] { 1 });

                var request = BatchInsertPreflight.CreateFolderRequest(
                    root,
                    includeRootImages: true,
                    includeSubFolderImages: true,
                    minHeight: 30f,
                    needDescription: true,
                    useFileNameAsDescription: true,
                    useFolderNameAsDescription: false,
                    removeFilenameNumberPrefix: false,
                    needAutoNumbering: true,
                    useNativeNumbering: false,
                    numberAlignment: 2,
                    numberPosition: 1);

                Assert.Equal(3, request.Groups.Count);
                Assert.True(request.Groups[0].CreateTitleRow);
                Assert.Equal(new DirectoryInfo(root).Name, request.Groups[0].Title);
                Assert.Equal("sub-2", request.Groups[1].Title);
                Assert.Equal("sub-10", request.Groups[2].Title);
                Assert.Equal(3, request.Groups.Sum(group => group.Files.Length));
            }
            finally
            {
                if (Directory.Exists(root))
                {
                    Directory.Delete(root, recursive: true);
                }
            }
        }

        [Theory]
        [InlineData(false, false, false)]
        [InlineData(true, false, true)]
        [InlineData(false, true, true)]
        [InlineData(true, true, true)]
        public void Folder_scope_requires_at_least_one_range(bool includeRoot, bool includeSubFolder, bool expected)
        {
            Assert.Equal(expected, BatchInsertPreflight.IsFolderScopeValid(includeRoot, includeSubFolder));
        }

        [Fact]
        public void Selected_request_is_one_non_title_group_and_keeps_input_order()
        {
            string[] files = { "C:\\images\\02.jpg", "C:\\images\\01.jpg" };

            var request = BatchInsertPreflight.CreateSelectedRequest(
                files,
                minHeight: 30f,
                needDescription: false,
                useFileNameAsDescription: true,
                useFolderNameAsDescription: false,
                removeFilenameNumberPrefix: false,
                needAutoNumbering: false,
                useNativeNumbering: false,
                numberAlignment: 2,
                numberPosition: 1);

            Assert.Single(request.Groups);
            Assert.False(request.Groups[0].CreateTitleRow);
            Assert.Equal(files, request.Groups[0].Files);
        }
    }
}
