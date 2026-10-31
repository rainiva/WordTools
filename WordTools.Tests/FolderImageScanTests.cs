using System;
using System.IO;
using System.Linq;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class FolderImageScanTests : IDisposable
    {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "wordtools-folders-" + Guid.NewGuid().ToString("N"));

        public FolderImageScanTests()
        {
            AddPhoto("root.jpg");
            AddPhoto(@"workshop2\photo10.jpg");
            AddPhoto(@"workshop2\photo2.jpg");
            AddPhoto(@"workshop2\device\photo.jpg");
            AddPhoto(@"workshop2\empty\level3\photo.jpg");
            AddPhoto(@"workshop2\empty\level3\level4\photo.jpg");
            AddPhoto(@"workshop10\device\photo.jpg");
        }

        private void AddPhoto(string relative)
        {
            string path = Path.Combine(_root, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllBytes(path, new byte[] { 1 });
        }

        [Theory]
        [InlineData(1, 2)]
        [InlineData(2, 4)]
        [InlineData(3, 5)]
        [InlineData(0, 6)]
        public void Depth_counts_from_selected_root_and_traverses_empty_parents(int depth, int expectedGroups)
        {
            var groups = FileService.ScanImageFolders(_root, true, true, new FolderInsertOptions(depth));
            Assert.Equal(expectedGroups, groups.Count);
        }

        [Fact]
        public void Root_scope_is_independent_of_subfolder_depth()
        {
            var rootOnly = FileService.ScanImageFolders(_root, true, false, new FolderInsertOptions(0));
            Assert.Single(rootOnly);
            Assert.Equal(_root, rootOnly[0].FolderPath);
            var subOnly = FileService.ScanImageFolders(_root, false, true, new FolderInsertOptions(2));
            Assert.Equal(3, subOnly.Count);
            Assert.DoesNotContain(subOnly, group => group.FolderPath == _root);
        }

        [Fact]
        public void Folder_groups_preserve_tree_order_and_image_natural_order()
        {
            var groups = FileService.ScanImageFolders(_root, false, true, new FolderInsertOptions(2));
            Assert.Equal(new[] { "workshop2", @"workshop2\device", @"workshop10\device" },
                groups.Select(group => Path.GetRelativePath(_root, group.FolderPath)));
            Assert.Equal(new[] { "photo2.jpg", "photo10.jpg" }, groups[0].Files.Select(Path.GetFileName));
        }

        [Fact]
        public void Folder_request_separates_display_title_from_description_name()
        {
            var request = BatchInsertPreflight.CreateFolderRequest(_root, false, true,
                BatchInsertOptions.Create(2, false, 30f, BatchDescriptionMode.FolderName),
                new FolderInsertOptions(2, FolderTitleFormat.RelativePath));
            Assert.Equal(@"workshop2\device", request.Groups[1].Title);
            Assert.Equal("device", request.Groups[1].FolderName);
            Assert.Equal(4, request.CountFiles());
        }

        [Fact]
        public void Missing_directory_is_not_a_successful_empty_scan()
        {
            string missing = Path.Combine(_root, "missing");
            var error = Assert.Throws<IOException>(() => FileService.ScanImageFolders(missing, true, true, new FolderInsertOptions()));
            Assert.Contains(missing, error.Message);
            Assert.IsType<FileNotFoundException>(error.InnerException);
        }

        public void Dispose() => Directory.Delete(_root, true);
    }
}
