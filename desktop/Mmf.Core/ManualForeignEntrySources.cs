namespace Mmf.Core;

// Public preflight exposes only whether two references can identify distinct source locations.
// No change to the registration engine or its accounting/authorization rules.
public static class ManualForeignEntrySources
{
    public static bool AreDistinct(string? first,string? second)=>
        ManualTransferDraftBook.TryForeignIdentityKey(first,out var a)&&ManualTransferDraftBook.TryForeignIdentityKey(second,out var b)&&a!=b;
}
