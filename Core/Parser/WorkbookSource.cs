using System.IO;

namespace ExcelTurboRunner.Core.Parser;

internal readonly record struct WorkbookVersion(long Length, DateTime LastWriteUtc)
{
    internal static WorkbookVersion From(FileStream source) =>
        new(source.Length, File.GetLastWriteTimeUtc(source.SafeFileHandle));

    internal void Check(FileStream source)
    {
        if (this != From(source))
            throw new IOException("工作簿已发生变化，请等待保存完成后重新拖入。");
    }
}

/// <summary>仅读取磁盘上已保存的文件。允许 Excel 保留写句柄及通过替换文件完成保存。</summary>
internal static class WorkbookSource
{
    // 共享冲突出现在打开文件时，区域锁也可能在 ZIP 读取过程中触发。每次重试从新句柄开始。
    internal static T Read<T>(string path, Func<FileStream, T> read, CancellationToken token = default)
    {
        for (int attempt = 0; ; attempt++)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                return read(source);
            }
            catch (IOException ex) when (ex.HResult is unchecked((int)0x80070020) or unchecked((int)0x80070021))
            {
                if (attempt == 4)
                    throw new IOException("工作簿仍被其他程序占用，暂时无法读取。请保存并关闭该工作簿，或另存一份副本后重新拖入。", ex);
                if (token.CanBeCanceled) token.WaitHandle.WaitOne(100 << attempt);
                else Thread.Sleep(100 << attempt);
            }
        }
    }

    // 一次作业只读一次原件。后续分片、还原 VBA 及校验均使用同一份快照。
    internal static string CreateSnapshot(string path, string destination, WorkbookVersion? expected,
        CancellationToken token) => Read(path, source =>
    {
        var version = WorkbookVersion.From(source);
        if (expected.HasValue && expected.Value != version)
            throw new IOException("工作簿已发生变化，请重新拖入后再运行。");

        var output = new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        try
        {
            using (output)
            {
                source.CopyTo(output);
                version.Check(source);
                if (output.Length != version.Length)
                    throw new IOException("复制时工作簿大小发生变化，请等待保存完成后重新拖入。");
            }
            return destination;
        }
        catch
        {
            File.Delete(destination);
            throw;
        }
    }, token);
}
