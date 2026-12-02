using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

internal static class Launcher
{
    private static bool EnglishLanguage()
    {
        try
        {
            string settings = Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiteratureDesk"), "settings.json");
            return File.Exists(settings) && Regex.IsMatch(File.ReadAllText(settings, Encoding.UTF8), "\"language\"\\s*:\\s*\"en-US\"", RegexOptions.IgnoreCase);
        }
        catch { return false; }
    }

    [STAThread]
    private static int Main()
    {
        bool english = EnglishLanguage();
        string title = "LitCab";
        string program = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "LitCab.ps1");
        string log = Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiteratureDesk"), "startup.log");
        try
        {
            if (!File.Exists(program)) throw new FileNotFoundException(english ? "The program file is missing." : "程序文件缺失。", program);
            string powershell = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
            var info = new ProcessStartInfo(powershell, "-NoLogo -NoProfile -ExecutionPolicy Bypass -STA -File \"" + program + "\"");
            info.WorkingDirectory = AppDomain.CurrentDomain.BaseDirectory;
            info.UseShellExecute = false;
            info.CreateNoWindow = true;
            info.RedirectStandardError = true;
            var errors = new StringBuilder();
            using (var process = new Process())
            {
                process.StartInfo = info;
                process.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e) { if (e.Data != null) { lock (errors) errors.AppendLine(e.Data); } };
                process.Start();
                process.BeginErrorReadLine();
                process.WaitForExit();
                if (process.ExitCode != 0)
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(log));
                    File.AppendAllText(log, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " PowerShell exit code: " + process.ExitCode + Environment.NewLine + errors + Environment.NewLine, Encoding.UTF8);
                    MessageBox.Show((english ? "LitCab could not start. Details were written to: " : "程序未能正常启动。详细信息已写入：") + log, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                return process.ExitCode;
            }
        }
        catch (Exception error)
        {
            try { Directory.CreateDirectory(Path.GetDirectoryName(log)); File.AppendAllText(log, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + error + Environment.NewLine, Encoding.UTF8); } catch { }
            MessageBox.Show((english ? "Could not start LitCab: " : "无法启动LitCab：") + error.Message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }
}
