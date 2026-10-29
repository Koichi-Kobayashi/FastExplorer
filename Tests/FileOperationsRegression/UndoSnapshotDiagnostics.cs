using System.Collections;
using System.Reflection;
using FastExplorer.Models;

internal static partial class Program
{
    // Failure-only observation: leave the original assertion and all Undo guards intact.
    private static void DumpUndoSnapshotDifference(CopyOperation operation, string target)
    {
        const BindingFlags instance = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = typeof(CopyOperation);
        object? saved = type.GetField("_snapshot", instance)!.GetValue(operation);
        var location = type.GetField("_destinationLocation", instance)!.GetValue(operation);
        Console.WriteLine("UNDO rejected; target=" + target + "; parentsCurrent=" + location?.GetType().GetProperty("IsCurrent", instance)!.GetValue(location));
        if (saved == null) { Console.WriteLine("No initial snapshot was captured."); return; }
        try
        {
            object current = type.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [target, true, null])!;
            foreach (var property in saved.GetType().GetProperties())
            {
                if (property.GetValue(saved) is not IDictionary before || property.GetValue(current) is not IDictionary after) continue;
                foreach (DictionaryEntry entry in after)
                    Console.WriteLine($"UNDO {property.Name}[{entry.Key}] equal={Equals(before[entry.Key], entry.Value)}; expected={before[entry.Key]}; actual={entry.Value}");
            }
        }
        catch (TargetInvocationException error)
        {
            var cause = error.InnerException ?? error;
            Console.WriteLine($"UNDO diagnostic capture failed; HRESULT=0x{cause.HResult:X8}; {cause}");
        }
    }
}
