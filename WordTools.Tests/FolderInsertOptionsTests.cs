using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class FolderInsertOptionsTests
    {
        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        public void Accepted_depth_is_preserved(int depth)
        {
            var options = new FolderInsertOptions(depth, FolderTitleFormat.RelativePath);
            Assert.Equal(depth, options.MaxDepth);
            Assert.Equal(FolderTitleFormat.RelativePath, options.TitleFormat);
        }

        [Theory]
        [InlineData(-1)]
        [InlineData(4)]
        public void Invalid_depth_is_rejected(int depth)
            => Assert.Throws<ArgumentOutOfRangeException>(() => new FolderInsertOptions(depth));

        [Fact]
        public void Invalid_title_format_is_rejected()
            => Assert.Throws<ArgumentOutOfRangeException>(() => new FolderInsertOptions(1, (FolderTitleFormat)2));

        [Theory]
        [InlineData(@"D:\photos", @"D:\photos\workshop\device", @"workshop\device")]
        [InlineData(@"D:\photos\", @"D:\photos\workshop", "workshop")]
        [InlineData(@"\\server\share\photos", @"\\server\share\photos\workshop\device", @"workshop\device")]
        public void Relative_title_is_bounded_by_normalized_root(string root, string folder, string title)
            => Assert.Equal(title, new FolderInsertOptions(2, FolderTitleFormat.RelativePath).BuildTitle(root, folder));

        [Fact]
        public void Similar_prefix_does_not_authorize_sibling_directory()
            => Assert.Throws<ArgumentException>(() => new FolderInsertOptions().BuildTitle(@"D:\photos", @"D:\photos2\device"));

        [Theory]
        [InlineData(@"workshop\73-XP770-2", "73-XP770-2", true)]
        [InlineData(@"workshop\device", "device", true)]
        [InlineData(@"workshop\..\device", null, false)]
        [InlineData(@"workshop\\device", null, false)]
        [InlineData(@"D:\workshop\device", null, false)]
        [InlineData(@"\\server\share\device", null, false)]
        [InlineData("workshop/device", null, false)]
        [InlineData("device", null, false)]
        public void Relative_title_reader_accepts_only_directory_components(string title, string expected, bool accepted)
        {
            Assert.Equal(accepted, FolderInsertOptions.TryReadRelativeFolderName(title, out var folderName));
            Assert.Equal(expected, folderName);
        }
    }
}
