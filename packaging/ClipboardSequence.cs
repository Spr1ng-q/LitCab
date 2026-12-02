using System.Runtime.InteropServices;
public static class LiteratureClipboardSequence
{
    [DllImport("user32.dll")]
    public static extern uint GetClipboardSequenceNumber();
}
