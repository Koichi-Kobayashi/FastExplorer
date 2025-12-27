using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;

namespace FastExplorer.Models
{
    /// <summary>
    /// デザイン時（XAMLデザイナー）用のFileSystemItemサンプルデータクラス
    /// </summary>
    public class DesignTimeFileSystemItem
    {
        /// <summary>
        /// デザイン時用のサンプルデータリストを取得します（静的プロパティ）
        /// </summary>
        public static ObservableCollection<FileSystemItem> SampleItems { get; } = new ObservableCollection<FileSystemItem>
        {
            new FileSystemItem
            {
                Name = "Documents",
                FullPath = @"C:\Users\Sample\Documents",
                Extension = "",
                Size = 0,
                LastModified = DateTime.Now.AddDays(-5),
                IsDirectory = true,
                Attributes = FileAttributes.Directory
            },
            new FileSystemItem
            {
                Name = "report.pdf",
                FullPath = @"C:\Users\Sample\Documents\report.pdf",
                Extension = ".pdf",
                Size = 2048576, // 2 MB
                LastModified = DateTime.Now.AddDays(-2),
                IsDirectory = false,
                Attributes = FileAttributes.Normal
            },
            new FileSystemItem
            {
                Name = "image.jpg",
                FullPath = @"C:\Users\Sample\Documents\image.jpg",
                Extension = ".jpg",
                Size = 5242880, // 5 MB
                LastModified = DateTime.Now.AddDays(-1),
                IsDirectory = false,
                Attributes = FileAttributes.Normal
            },
            new FileSystemItem
            {
                Name = "spreadsheet.xlsx",
                FullPath = @"C:\Users\Sample\Documents\spreadsheet.xlsx",
                Extension = ".xlsx",
                Size = 10485760, // 10 MB
                LastModified = DateTime.Now.AddHours(-3),
                IsDirectory = false,
                Attributes = FileAttributes.Normal
            },
            new FileSystemItem
            {
                Name = "Projects",
                FullPath = @"C:\Users\Sample\Projects",
                Extension = "",
                Size = 0,
                LastModified = DateTime.Now.AddDays(-10),
                IsDirectory = true,
                Attributes = FileAttributes.Directory
            },
            new FileSystemItem
            {
                Name = "readme.txt",
                FullPath = @"C:\Users\Sample\Documents\readme.txt",
                Extension = ".txt",
                Size = 1024, // 1 KB
                LastModified = DateTime.Now.AddHours(-1),
                IsDirectory = false,
                Attributes = FileAttributes.Normal
            },
            new FileSystemItem
            {
                Name = "video.mp4",
                FullPath = @"C:\Users\Sample\Documents\video.mp4",
                Extension = ".mp4",
                Size = 1073741824, // 1 GB
                LastModified = DateTime.Now.AddDays(-7),
                IsDirectory = false,
                Attributes = FileAttributes.Normal
            },
            new FileSystemItem
            {
                Name = "archive.zip",
                FullPath = @"C:\Users\Sample\Documents\archive.zip",
                Extension = ".zip",
                Size = 52428800, // 50 MB
                LastModified = DateTime.Now.AddDays(-3),
                IsDirectory = false,
                Attributes = FileAttributes.Normal
            }
        };
    }
}
