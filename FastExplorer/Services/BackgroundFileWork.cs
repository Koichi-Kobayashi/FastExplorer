using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace FastExplorer.Services;

/// <summary>終了時に、バックグラウンドのファイル変更を途中で打ち切らないための追跡。</summary>
internal static class BackgroundFileWork
{
    private static readonly object Gate = new();
    private static readonly HashSet<Task> Active = new();

    internal static bool IsRunning { get { lock (Gate) return Active.Count != 0; } }

    internal static Task<T> Run<T>(Func<T> work) => Track(Task.Run(work));
    internal static Task<T> RunAsync<T>(Func<Task<T>> work) => Track(Task.Run(work));

    private static Task<T> Track<T>(Task<T> task)
    {
        lock (Gate) Active.Add(task);
        _ = RemoveWhenCompletedAsync(task);
        return task;
    }

    private static async Task RemoveWhenCompletedAsync(Task task)
    {
        try { await task.ConfigureAwait(false); }
        catch { /* 呼び出し元が失敗を処理する。終了待機は続行する。 */ }
        finally { lock (Gate) Active.Remove(task); }
    }

    internal static async Task WaitForCompletionAsync()
    {
        while (true)
        {
            Task[] pending;
            lock (Gate) pending = Active.ToArray();
            if (pending.Length == 0) return;
            try { await Task.WhenAll(pending).ConfigureAwait(false); }
            catch { /* 失敗した操作も終了したことを確認してから閉じる。 */ }
            // 完了通知の継続がまだ追跡対象を外していない場合も、空回りしない。
            lock (Gate) foreach (var task in pending) if (task.IsCompleted) Active.Remove(task);
        }
    }
}
