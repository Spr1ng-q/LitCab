using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

 [DataContract]
internal sealed class AppSettings
{
    [DataMember(Name = "filesRoot")] public string FilesRoot;
    [DataMember(Name = "sidebarFontSize")] public int SidebarFontSize;
    [DataMember(Name = "tableFontSize")] public int TableFontSize;
    [DataMember(Name = "language")] public string Language;
}

internal static class Installer
{
    private static readonly string[] Names = { "LitCab.exe", "LitCab.ps1", "LitCabClipboardSequence.dll", @"assets\collapse-all.png", @"assets\app-icon.png", @"assets\app-icon.ico", @"locales\en-US.json", "installed.marker" };
    private static readonly string[] Resources = { "payload.launcher", "payload.script", "payload.clipboard", "payload.icon", "payload.appicon", "payload.appico", "payload.locale", "payload.marker" };
    private static readonly string[] LegacyNames = { "LitIsle.exe", "LitIsle.ps1", "LitIsleClipboardSequence.dll", "LiteratureDesk.exe", "LiteratureDesk.ps1", "LiteratureClipboardSequence.dll" };
    private const string ProductName = "LitCab";
    private const string Version = "1.4.0";
    private static bool EnglishUi;
    private static string Tr(string chinese, string english) { return EnglishUi ? english : chinese; }
    private static string DisplayName { get { return ProductName; } }
#if INSTALLER_TEST
    private const string RegistryPath = @"Software\LiteratureDeskInstallerCompatibilityTest";
    private const string MutexName = @"Local\LiteratureDeskInstallerCompatibilityTest";
    private static string TestRoot { get { string value = Environment.GetEnvironmentVariable("LITERATUREDESK_INSTALLER_TEST_ROOT"); if (string.IsNullOrEmpty(value)) throw new InvalidOperationException("Test root is missing."); return value; } }
    private static string DefaultInstallParent { get { return Path.Combine(TestRoot, "Programs"); } }
    private static string DataPath { get { return Path.Combine(TestRoot, "Data"); } }
    private static string StartMenuFolder { get { return Path.Combine(TestRoot, "StartMenu"); } }
    private static string DesktopFolder { get { return Path.Combine(TestRoot, "Desktop"); } }
#else
    private const string RegistryPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\LiteratureDesk";
    private const string MutexName = @"Local\LiteratureDeskLibrary";
    private static string DefaultInstallParent { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs"); } }
    private static string DataPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiteratureDesk"); } }
    private static string StartMenuFolder { get { return Environment.GetFolderPath(Environment.SpecialFolder.Programs); } }
    private static string DesktopFolder { get { return Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory); } }
#endif
    private static string StartMenuLink { get { return Path.Combine(StartMenuFolder, DisplayName + ".lnk"); } }
    private static string DesktopLink { get { return Path.Combine(DesktopFolder, DisplayName + ".lnk"); } }
    private static string PersonalSettingsPath { get { return Path.Combine(DataPath, "settings.json"); } }
    private static string InstallLocationRecordPath { get { return Path.Combine(DataPath, "install-location.txt"); } }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool MoveFileEx(string source, string destination, int flags);

    [STAThread]
    private static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        try
        {
            if (args.Length == 1 && args[0] == "--list")
            {
                foreach (string name in Names) Console.WriteLine(name);
                return 0;
            }
            if (args.Length == 2 && args[0] == "--extract")
            {
                Extract(args[1]);
                return 0;
            }
            if (args.Length >= 3 && args.Length <= 4 && args[0] == "/uninstall-run") return UninstallNow(int.Parse(args[1]), args[2], args.Length == 4 && args[3] == "1");
            if (args.Length == 1 && args[0] == "/uninstall") return BeginUninstall();
            Application.Run(new InstallerWindow());
            return 0;
        }
        catch (Exception error)
        {
            MessageBox.Show(error.Message, DisplayName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    private static void Extract(string path)
    {
        string root = Path.GetFullPath(path);
        Directory.CreateDirectory(root);
        for (int i = 0; i < Names.Length; i++)
        {
            string destination = Path.Combine(root, Names[i]);
            Directory.CreateDirectory(Path.GetDirectoryName(destination));
            using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream(Resources[i]))
            {
                if (input == null) throw new InvalidOperationException(Tr("安装包中缺少程序文件：", "The setup package is missing: ") + Names[i]);
                using (Stream output = File.Create(destination)) input.CopyTo(output);
            }
        }
    }

    private static string NormalizeDirectory(string path, bool allowDriveRoot = false)
    {
        if (string.IsNullOrWhiteSpace(path)) throw new InvalidOperationException(Tr("请选择文件夹。", "Choose a folder."));
        string value = path.Trim().Trim('"');
        bool absoluteDrive = value.Length >= 3 && value[1] == ':' && (value[2] == '\\' || value[2] == '/');
        bool absoluteNetwork = value.StartsWith(@"\\", StringComparison.Ordinal);
        if (!Path.IsPathRooted(value) || (!absoluteDrive && !absoluteNetwork)) throw new InvalidOperationException(Tr("请输入完整的文件夹路径。", "Enter a full folder path."));
        string full = Path.GetFullPath(value);
        if (string.Equals(full, Path.GetPathRoot(full), StringComparison.OrdinalIgnoreCase))
        {
            if (allowDriveRoot) return full;
            throw new InvalidOperationException(Tr("不能将磁盘根目录用作程序安装目录。", "The drive root cannot be used as the program folder."));
        }
        return full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    }

    private static string ProductFolder(string chosenParent)
    {
        string parent = NormalizeDirectory(chosenParent, true);
        return string.Equals(Path.GetFileName(parent), ProductName, StringComparison.OrdinalIgnoreCase)
            ? parent : NormalizeDirectory(Path.Combine(parent, ProductName));
    }

    private static bool SamePath(string first, string second)
    {
        return string.Equals(first, second, StringComparison.OrdinalIgnoreCase);
    }

    private static bool PathsOverlap(string first, string second)
    {
        return SamePath(first, second) || first.StartsWith(second + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || second.StartsWith(first + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
    }

    private static string RegisteredInstallPath()
    {
        if (File.Exists(InstallLocationRecordPath))
        {
            string recorded = NormalizeDirectory(File.ReadAllText(InstallLocationRecordPath, Encoding.UTF8));
            if (File.Exists(Path.Combine(recorded, "installed.marker"))) return recorded;
        }
#if !INSTALLER_TEST
        try
        {
        using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RegistryPath))
        {
            object value = key == null ? null : key.GetValue("InstallLocation");
            return value is string && !string.IsNullOrWhiteSpace((string)value) ? NormalizeDirectory((string)value) : null;
        }
        }
        catch (UnauthorizedAccessException) { return null; }
        catch (System.Security.SecurityException) { return null; }
#else
        return null;
#endif
    }

    private static void RegisterInstall(string root, string uninstaller)
    {
        Directory.CreateDirectory(DataPath);
        File.WriteAllText(InstallLocationRecordPath, root, new UTF8Encoding(false));
#if !INSTALLER_TEST
        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RegistryPath))
        {
            key.SetValue("DisplayName", DisplayName);
            key.SetValue("DisplayVersion", Version);
            key.SetValue("Publisher", ProductName);
            key.SetValue("InstallLocation", root);
            key.SetValue("DisplayIcon", Path.Combine(root, Names[0]));
            key.SetValue("UninstallString", "\"" + uninstaller + "\" /uninstall");
            key.SetValue("NoModify", 1, RegistryValueKind.DWord);
            key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
        }
#endif
    }

    private static void UnregisterInstall()
    {
        if (File.Exists(InstallLocationRecordPath)) File.Delete(InstallLocationRecordPath);
#if !INSTALLER_TEST
        Registry.CurrentUser.DeleteSubKey(RegistryPath, false);
#endif
    }

    private static string SettingsSourcePath()
    {
        if (File.Exists(PersonalSettingsPath)) return PersonalSettingsPath;
        // Legacy settings are read from this computer only when setup remains in the checkout's dist folder.
        string setupFolder = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        DirectoryInfo checkout = Directory.GetParent(setupFolder);
        if (checkout != null && string.Equals(new DirectoryInfo(setupFolder).Name, "dist", StringComparison.OrdinalIgnoreCase)
            && File.Exists(Path.Combine(checkout.FullName, "LiteratureDesk.ps1"))
            && File.Exists(Path.Combine(checkout.FullName, "settings.json"))) return Path.Combine(checkout.FullName, "settings.json");
        return null;
    }

    private static AppSettings ReadSettings(string source)
    {
        if (source == null) return new AppSettings { SidebarFontSize = 16, TableFontSize = 15, Language = "zh-CN" };
        try
        {
            using (var input = File.OpenRead(source))
            {
                var settings = (AppSettings)new DataContractJsonSerializer(typeof(AppSettings)).ReadObject(input);
                if (settings.SidebarFontSize < 12 || settings.SidebarFontSize > 24) settings.SidebarFontSize = 16;
                if (settings.TableFontSize < 12 || settings.TableFontSize > 24) settings.TableFontSize = 15;
                if (settings.Language != "en-US") settings.Language = "zh-CN";
                return settings;
            }
        }
        catch (Exception error) { throw new InvalidOperationException(Tr("无法读取现有附件设置：", "Could not read existing attachment settings: ") + error.Message); }
    }

    private static string CurrentAttachmentRoot(AppSettings settings)
    {
        if (!string.IsNullOrWhiteSpace(settings.FilesRoot)) return NormalizeDirectory(settings.FilesRoot);
        return Path.Combine(DataPath, "files");
    }

    private static void LoadInstalledLanguage()
    {
        try { EnglishUi = ReadSettings(File.Exists(PersonalSettingsPath) ? PersonalSettingsPath : null).Language == "en-US"; }
        catch { EnglishUi = false; }
    }

    private static void WriteSettingsFile(string target, string json)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(target));
        string temporary = target + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(temporary, json, new UTF8Encoding(false));
            if (File.Exists(target)) File.Replace(temporary, target, null);
            else File.Move(temporary, target);
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }

    private static void SaveSettings(AppSettings settings, string filesRoot, string source)
    {
        settings.FilesRoot = filesRoot;
        if (source == null) settings.Language = EnglishUi ? "en-US" : "zh-CN";
        string json;
        using (var buffer = new MemoryStream())
        {
            new DataContractJsonSerializer(typeof(AppSettings)).WriteObject(buffer, settings);
            json = Encoding.UTF8.GetString(buffer.ToArray());
        }
        WriteSettingsFile(PersonalSettingsPath, json);
        if (source != null && !SamePath(Path.GetFullPath(source), Path.GetFullPath(PersonalSettingsPath))) WriteSettingsFile(source, json);
    }

    private sealed class AppLock : IDisposable
    {
        private readonly System.Threading.Mutex mutex;
        internal AppLock()
        {
            mutex = new System.Threading.Mutex(false, MutexName);
            bool acquired;
            try { acquired = mutex.WaitOne(0); }
            catch (System.Threading.AbandonedMutexException) { acquired = true; }
            if (!acquired)
            {
                mutex.Dispose();
                throw new InvalidOperationException(Tr("请先关闭正在运行的LitCab，再安装或迁移附件。", "Close LitCab before installing or moving attachments."));
            }
        }
        public void Dispose() { mutex.ReleaseMutex(); mutex.Dispose(); }
    }

    private static string FileHash(string path)
    {
        using (var sha = SHA256.Create())
        using (var file = File.OpenRead(path)) return BitConverter.ToString(sha.ComputeHash(file));
    }

    private static IEnumerable<string> AttachmentFiles(string root)
    {
        var pending = new Stack<string>();
        pending.Push(root);
        while (pending.Count > 0)
        {
            string folder = pending.Pop();
            if ((File.GetAttributes(folder) & FileAttributes.ReparsePoint) != 0) throw new InvalidOperationException(Tr("附件目录包含链接，无法安全迁移：", "An attachment folder contains a link and cannot be moved safely: ") + folder);
            foreach (string file in Directory.GetFiles(folder))
            {
                if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0) throw new InvalidOperationException(Tr("附件目录包含链接，无法安全迁移：", "An attachment folder contains a link and cannot be moved safely: ") + file);
                yield return file;
            }
            foreach (string child in Directory.GetDirectories(folder)) pending.Push(child);
        }
    }

    private static void VerifyAttachments(string oldRoot, string newRoot)
    {
        foreach (string source in AttachmentFiles(oldRoot))
        {
            string relative = source.Substring(oldRoot.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string destination = Path.Combine(newRoot, relative);
            if (!File.Exists(destination) || !SamePath(FileHash(source), FileHash(destination)))
                throw new InvalidOperationException(Tr("附件校验失败，原目录已保留：", "Attachment verification failed; the original folder was kept: ") + relative);
        }
    }

    private static void CopyAttachments(string oldRoot, string newRoot, bool hasPreviousSettings)
    {
        if (SamePath(oldRoot, newRoot)) { Directory.CreateDirectory(newRoot); return; }
        if (PathsOverlap(oldRoot, newRoot)) throw new InvalidOperationException(Tr("新的附件目录不能包含旧目录，也不能位于旧目录内部。", "The new attachment folder cannot contain or be inside the old folder."));
        if (!Directory.Exists(oldRoot))
        {
            if (hasPreviousSettings) throw new InvalidOperationException(Tr("旧附件目录无法访问，不能安全迁移：", "The old attachment folder is unavailable: ") + oldRoot);
            Directory.CreateDirectory(newRoot);
            return;
        }
        Directory.CreateDirectory(newRoot);
        foreach (string source in AttachmentFiles(oldRoot))
        {
            string relative = source.Substring(oldRoot.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string destination = Path.Combine(newRoot, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(destination));
            if (!File.Exists(destination)) File.Copy(source, destination);
            if (!SamePath(FileHash(source), FileHash(destination))) throw new InvalidOperationException(Tr("附件迁移校验失败或目标位置存在同名的不同文件：", "Attachment verification failed or a different file exists at the destination: ") + relative);
        }
    }

    private static string ResolveUnavailableAttachmentRoot(string oldRoot, string sourceSettings, List<string> warnings, out bool skipMigration)
    {
        skipMigration = sourceSettings != null && !Directory.Exists(oldRoot);
        return oldRoot;
    }

    private static void RemoveProgramFiles(string root)
    {
        if (!File.Exists(Path.Combine(root, "installed.marker"))) throw new InvalidOperationException(Tr("所选目录不是本安装程序创建的程序目录：", "This folder was not created by LitCab setup: ") + root);
        foreach (string name in Names)
        {
            string file = Path.Combine(root, name);
            if (File.Exists(file)) File.Delete(file);
        }
        foreach (string name in LegacyNames)
        {
            string file = Path.Combine(root, name);
            if (File.Exists(file)) File.Delete(file);
        }
        string uninstaller = Path.Combine(root, "Uninstall.exe");
        if (File.Exists(uninstaller)) File.Delete(uninstaller);
        string assets = Path.Combine(root, "assets");
        if (Directory.Exists(assets) && Directory.GetFileSystemEntries(assets).Length == 0) Directory.Delete(assets);
        string locales = Path.Combine(root, "locales");
        if (Directory.Exists(locales) && Directory.GetFileSystemEntries(locales).Length == 0) Directory.Delete(locales);
        if (Directory.Exists(root) && Directory.GetFileSystemEntries(root).Length == 0) Directory.Delete(root);
    }

    private static string Install(string chosenProgramParent, string chosenAttachmentParent)
    {
        using (var appLock = new AppLock())
        {
        string root = ProductFolder(chosenProgramParent);
        string attachmentParent = ProductFolder(chosenAttachmentParent);
        string newFilesRoot = NormalizeDirectory(Path.Combine(attachmentParent, "files"));
        string dataRoot = NormalizeDirectory(DataPath);
        string sourceSettings = SettingsSourcePath();
        AppSettings settings = ReadSettings(sourceSettings);
        string oldFilesRoot = CurrentAttachmentRoot(settings);
        var warnings = new List<string>();
        bool skipMissingSource;
        oldFilesRoot = ResolveUnavailableAttachmentRoot(oldFilesRoot, sourceSettings, warnings, out skipMissingSource);
        bool sharedProgramAndAttachments = SamePath(newFilesRoot, Path.Combine(root, "files"));
        if (PathsOverlap(root, dataRoot) ||
            (PathsOverlap(root, newFilesRoot) && !sharedProgramAndAttachments) ||
            (!skipMissingSource && PathsOverlap(root, oldFilesRoot) && !(sharedProgramAndAttachments && SamePath(oldFilesRoot, newFilesRoot))))
            throw new InvalidOperationException(Tr("程序安装目录不能与文献数据或附件目录重叠。", "The program folder cannot overlap the library or attachment folders."));
        if (Directory.Exists(root) && !File.Exists(Path.Combine(root, "installed.marker")))
        {
            foreach (string name in Names)
                if (File.Exists(Path.Combine(root, name))) throw new InvalidOperationException(Tr("目标目录已有同名程序文件，请另选安装目录。", "The destination already contains program files. Choose another folder."));
            if (File.Exists(Path.Combine(root, "Uninstall.exe"))) throw new InvalidOperationException(Tr("目标目录已有同名卸载程序，请另选安装目录。", "The destination already contains Uninstall.exe. Choose another folder."));
        }
        string previousInstall = RegisteredInstallPath();
        if (previousInstall != null && PathsOverlap(previousInstall, newFilesRoot) &&
            !(sharedProgramAndAttachments && SamePath(previousInstall, root)))
            throw new InvalidOperationException(Tr("附件保存位置不能位于已安装程序的目录内。", "Attachments cannot be stored inside the installed program folder."));
        CopyAttachments(oldFilesRoot, newFilesRoot, sourceSettings != null && !skipMissingSource);
        Extract(root);
        string uninstaller = Path.Combine(root, "Uninstall.exe");
        string current = Assembly.GetExecutingAssembly().Location;
        if (!SamePath(Path.GetFullPath(current), Path.GetFullPath(uninstaller))) File.Copy(current, uninstaller, true);
        if (!File.Exists(uninstaller)) throw new InvalidOperationException(Tr("卸载程序未能写入安装目录。", "The uninstaller could not be written to the installation folder."));
        if (previousInstall != null) RemoveOwnedShortcuts(previousInstall);
        try { CreateShortcut(StartMenuLink, Path.Combine(root, Names[0]), root); }
        catch (Exception error) { warnings.Add(Tr("开始菜单快捷方式创建失败，请从安装目录运行程序：", "Could not create the Start menu shortcut; run the program from its folder: ") + error.Message); }
        try { CreateShortcut(DesktopLink, Path.Combine(root, Names[0]), root); }
        catch (Exception error) { warnings.Add(Tr("桌面快捷方式创建失败：", "Could not create the desktop shortcut: ") + error.Message); }
        try { RegisterInstall(root, uninstaller); }
        catch (UnauthorizedAccessException) { warnings.Add(Tr("系统限制了卸载信息注册；需要卸载时请运行安装目录中的 Uninstall.exe。", "Windows blocked uninstall registration; run Uninstall.exe in the program folder to remove LitCab.")); }
        catch (System.Security.SecurityException) { warnings.Add(Tr("系统限制了卸载信息注册；需要卸载时请运行安装目录中的 Uninstall.exe。", "Windows blocked uninstall registration; run Uninstall.exe in the program folder to remove LitCab.")); }
        SaveSettings(settings, newFilesRoot, sourceSettings);
        if (!SamePath(oldFilesRoot, newFilesRoot) && Directory.Exists(oldFilesRoot))
        {
            if (!SamePath(Path.GetFileName(oldFilesRoot), "files")) warnings.Add(Tr("旧附件目录未自动删除，请手动检查：", "The old attachment folder was not removed; check it manually: ") + oldFilesRoot);
            else
            {
                try { VerifyAttachments(oldFilesRoot, newFilesRoot); Directory.Delete(oldFilesRoot, true); }
                catch (Exception error) { warnings.Add(Tr("附件已迁移，但旧目录删除失败：", "Attachments were moved, but the old folder could not be removed: ") + error.Message); }
            }
        }
        if (previousInstall != null && !SamePath(previousInstall, root) && Directory.Exists(previousInstall))
        {
            try { RemoveProgramFiles(previousInstall); }
            catch (Exception error) { warnings.Add(Tr("旧程序目录清理失败：", "Could not clean up the old program folder: ") + error.Message); }
        }
        return string.Join(Environment.NewLine, warnings.ToArray());
        }
    }

    private static void CreateShortcut(string shortcut, string target, string directory)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(shortcut));
        if (File.Exists(shortcut)) throw new IOException(Tr("同名快捷方式已存在：", "A shortcut with this name already exists: ") + shortcut);
        Type type = Type.GetTypeFromProgID("WScript.Shell");
        if (type == null) throw new InvalidOperationException(Tr("无法创建快捷方式。", "Could not create a shortcut."));
        object shell = Activator.CreateInstance(type);
        object link = type.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { shortcut });
        Type linkType = link.GetType();
        linkType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, link, new object[] { target });
        linkType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, link, new object[] { directory });
        linkType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, link, new object[] { target + ",0" });
        linkType.InvokeMember("Description", BindingFlags.SetProperty, null, link, new object[] { DisplayName });
        linkType.InvokeMember("Save", BindingFlags.InvokeMethod, null, link, new object[0]);
        Marshal.ReleaseComObject(link);
        Marshal.ReleaseComObject(shell);
    }

    private static bool IsOwnedLauncher(string root, string target)
    {
        string full = Path.GetFullPath(target);
        foreach (string name in Names)
            if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) && SamePath(full, Path.Combine(root, name))) return true;
        foreach (string name in LegacyNames)
            if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) && SamePath(full, Path.Combine(root, name))) return true;
        return false;
    }

    private static void RemoveOwnedShortcuts(string root)
    {
        string[] folders = { StartMenuFolder, DesktopFolder };
        string[] labels = { "LitCab", "LitIsle", "文屿", "文献管理系统" };
        foreach (string folder in folders)
        foreach (string label in labels)
        {
            string shortcut = Path.Combine(folder, label + ".lnk");
            if (!File.Exists(shortcut)) continue;
            Type type = Type.GetTypeFromProgID("WScript.Shell");
            if (type == null) continue;
            object shell = null, link = null;
            try
            {
                shell = Activator.CreateInstance(type);
                link = type.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { shortcut });
                object value = link.GetType().InvokeMember("TargetPath", BindingFlags.GetProperty, null, link, new object[0]);
                if (value is string && IsOwnedLauncher(root, (string)value))
                {
                    Marshal.ReleaseComObject(link); link = null;
                    Marshal.ReleaseComObject(shell); shell = null;
                    File.Delete(shortcut);
                }
            }
            catch (Exception) { }
            finally
            {
                if (link != null) Marshal.ReleaseComObject(link);
                if (shell != null) Marshal.ReleaseComObject(shell);
            }
        }
    }

    private static void DeleteOwnedDataTree(string path, string expectedLeaf)
    {
        string root = NormalizeDirectory(path);
        if (!string.Equals(Path.GetFileName(root), expectedLeaf, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException(Tr("拒绝删除名称不符合预期的数据目录：", "Refusing to delete a data folder with an unexpected name: ") + root);
        if (!Directory.Exists(root)) return;
        var directories = new List<string>();
        var files = new List<string>();
        var pending = new Stack<string>();
        pending.Push(root);
        while (pending.Count > 0)
        {
            string folder = pending.Pop();
            if ((File.GetAttributes(folder) & FileAttributes.ReparsePoint) != 0)
                throw new InvalidOperationException(Tr("数据目录包含链接，已停止删除：", "A data folder contains a link; deletion was stopped: ") + folder);
            directories.Add(folder);
            foreach (string file in Directory.GetFiles(folder))
            {
                if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidOperationException(Tr("数据目录包含链接，已停止删除：", "A data folder contains a link; deletion was stopped: ") + file);
                files.Add(file);
            }
            foreach (string child in Directory.GetDirectories(folder)) pending.Push(child);
        }
        foreach (string file in files) File.Delete(file);
        directories.Reverse();
        foreach (string folder in directories) Directory.Delete(folder, false);
    }

    private static int BeginUninstall()
    {
        LoadInstalledLanguage();
        string attachmentRoot = Path.Combine(DataPath, "files");
        bool attachmentLocationKnown = File.Exists(PersonalSettingsPath);
        try { attachmentRoot = CurrentAttachmentRoot(ReadSettings(attachmentLocationKnown ? PersonalSettingsPath : null)); }
        catch { attachmentLocationKnown = false; }
        bool removeUserData;
        using (var dialog = new Form())
        {
            dialog.Text = Tr("卸载LitCab", "Uninstall LitCab");
            dialog.ClientSize = new Size(590, 262);
            dialog.StartPosition = FormStartPosition.CenterScreen;
            dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
            dialog.MaximizeBox = false;
            dialog.MinimizeBox = false;
            dialog.Font = new Font("Microsoft YaHei UI", 9F);
            var heading = new Label { Text = Tr("卸载LitCab", "Uninstall LitCab"), Font = new Font("Microsoft YaHei UI", 15F, FontStyle.Bold), Location = new Point(24, 18), AutoSize = true };
            var detail = new Label { Text = Tr("默认保留文献库、附件和个人设置。", "Your library, attachments, and settings are kept by default."), Location = new Point(26, 65), Size = new Size(540, 24) };
            var deleteData = new CheckBox { Text = Tr("同时删除应用的所有数据（不可恢复）", "Also delete all app data (cannot be undone)"), Location = new Point(26, 102), Size = new Size(540, 26), Checked = false };
            var location = new Label { Text = Tr("附件目录：", "Attachment folder: ") + attachmentRoot, Location = new Point(45, 132), Size = new Size(520, 36), AutoEllipsis = true, ForeColor = Color.DimGray };
            var exported = new Label { Text = attachmentLocationKnown
                ? Tr("手动导出的备份文件不会被删除。", "Backup files you exported manually will not be deleted.")
                : Tr("设置文件缺失，可能无法定位自定义附件；手动备份不会删除。", "Settings are missing; custom attachments may not be found. Exported backups stay."), Location = new Point(45, 174), Size = new Size(520, 24), ForeColor = Color.DimGray };
            var uninstall = new Button { Text = Tr("卸载", "Uninstall"), DialogResult = DialogResult.OK, Location = new Point(378, 211), Size = new Size(86, 30) };
            var cancel = new Button { Text = Tr("取消", "Cancel"), DialogResult = DialogResult.Cancel, Location = new Point(479, 211), Size = new Size(86, 30) };
            dialog.Controls.Add(heading); dialog.Controls.Add(detail); dialog.Controls.Add(deleteData); dialog.Controls.Add(location); dialog.Controls.Add(exported); dialog.Controls.Add(uninstall); dialog.Controls.Add(cancel);
            dialog.AcceptButton = uninstall;
            dialog.CancelButton = cancel;
            if (dialog.ShowDialog() != DialogResult.OK) return 0;
            removeUserData = deleteData.Checked;
        }
        if (removeUserData && MessageBox.Show(
            Tr("将永久删除文献库、设置以及下列目录中的附件：\n", "The library, settings, and attachments in this folder will be permanently deleted:\n") + attachmentRoot + "\n\n" + Tr("确认继续卸载？", "Continue uninstalling?"),
            DisplayName, MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return 0;
        string copy = Path.Combine(Path.GetTempPath(), "LitCab-Uninstall-" + Guid.NewGuid().ToString("N") + ".exe");
        File.Copy(Assembly.GetExecutingAssembly().Location, copy);
        string root = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(copy, "/uninstall-run " + System.Diagnostics.Process.GetCurrentProcess().Id + " \"" + root + "\" " + (removeUserData ? "1" : "0")) { UseShellExecute = false });
        return 0;
    }

    private static int UninstallNow(int previousProcessId, string installedFolder, bool removeUserData)
    {
        LoadInstalledLanguage();
        try { using (var previous = System.Diagnostics.Process.GetProcessById(previousProcessId)) previous.WaitForExit(10000); }
        catch (ArgumentException) { }
        catch (System.ComponentModel.Win32Exception) { }
        using (var appLock = new AppLock())
        {
        string root = NormalizeDirectory(installedFolder);
        if (PathsOverlap(root, NormalizeDirectory(DataPath))) throw new InvalidOperationException(Tr("安装目录与个人数据目录重叠，已停止卸载。", "The program folder overlaps personal data; uninstall was stopped."));
        var warnings = new List<string>();
        string attachmentRoot = null;
        if (removeUserData)
        {
            if (!File.Exists(PersonalSettingsPath)) warnings.Add(Tr("设置文件不存在，无法确认自定义附件位置。", "Settings are missing; a custom attachment location could not be confirmed."));
            try { attachmentRoot = CurrentAttachmentRoot(ReadSettings(File.Exists(PersonalSettingsPath) ? PersonalSettingsPath : null)); }
            catch (Exception error) { warnings.Add(Tr("无法读取附件保存位置，可能需要手动清理附件：", "Could not read the attachment location; you may need to remove attachments manually: ") + error.Message); }
        }
        RemoveProgramFiles(root);
        RemoveOwnedShortcuts(root);
        try { UnregisterInstall(); }
        catch (UnauthorizedAccessException) { }
        catch (System.Security.SecurityException) { }
        if (removeUserData)
        {
            if (attachmentRoot != null)
            {
                try { DeleteOwnedDataTree(attachmentRoot, "files"); }
                catch (Exception error) { warnings.Add(Tr("附件目录未能完全删除：", "The attachment folder could not be fully deleted: ") + error.Message); }
            }
            try { DeleteOwnedDataTree(DataPath, "LiteratureDesk"); }
            catch (Exception error) { warnings.Add(Tr("文献库和设置未能完全删除：", "The library and settings could not be fully deleted: ") + error.Message); }
            try { DeleteOwnedDataTree(Path.Combine(root, "user-data"), "user-data"); }
            catch (Exception error) { warnings.Add(Tr("备用数据目录未能完全删除：", "The fallback data folder could not be fully deleted: ") + error.Message); }
            try { if (Directory.Exists(root) && Directory.GetFileSystemEntries(root).Length == 0) Directory.Delete(root); }
            catch (Exception error) { warnings.Add(Tr("程序目录未能完全清理：", "The program folder could not be fully removed: ") + error.Message); }
        }
#if !INSTALLER_TEST
        MoveFileEx(Assembly.GetExecutingAssembly().Location, null, 4);
        string message = removeUserData
            ? Tr("卸载完成，已尝试删除文献库、附件和个人设置。", "Uninstall complete. The library, attachments, and settings were removed where possible.")
            : Tr("卸载完成。文献库、附件和个人设置仍保存在本机。", "Uninstall complete. Your library, attachments, and settings remain on this computer.");
        if (warnings.Count > 0) message += Environment.NewLine + Environment.NewLine + string.Join(Environment.NewLine, warnings.ToArray());
        MessageBox.Show(message, DisplayName, MessageBoxButtons.OK, warnings.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
#endif
        return 0;
        }
    }

    private sealed class InstallerWindow : Form
    {
        private readonly Button install;
        private readonly Label status;
        private readonly Label titleLabel;
        private readonly Label detail;
        private readonly Label programLabel;
        private readonly Label programPreview;
        private readonly Label attachmentLabel;
        private readonly Label filesPreview;
        private readonly Button browseProgram;
        private readonly Button browseAttachment;
        private readonly ComboBox languageBox;
        private readonly TextBox programPath;
        private readonly TextBox attachmentParent;
        internal InstallerWindow()
        {
            EnglishUi = false;
            ClientSize = new Size(700, 425);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = Color.FromArgb(248, 249, 251);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimumSize = MaximumSize = Size;
            titleLabel = new Label { Text = ProductName, Font = new Font("Microsoft YaHei UI", 18F, FontStyle.Bold), Location = new Point(24, 18), AutoSize = true };
            languageBox = new ComboBox { Location = new Point(527, 25), Size = new Size(145, 27), DropDownStyle = ComboBoxStyle.DropDownList };
            languageBox.Items.AddRange(new object[] { "简体中文", "English (US)" });
            detail = new Label { Location = new Point(26, 69), Size = new Size(645, 25) };
            programLabel = new Label { Location = new Point(26, 104), AutoSize = true };
            string installed = RegisteredInstallPath();
            programPath = new TextBox { Text = installed == null ? DefaultInstallParent : Path.GetDirectoryName(installed), Location = new Point(26, 130), Size = new Size(520, 27) };
            browseProgram = new Button { Location = new Point(559, 128), Size = new Size(113, 29) };
            browseProgram.Click += delegate { BrowseForFolder(programPath, Tr("选择程序安装位置", "Choose the program location")); };
            programPreview = new Label { Location = new Point(26, 163), Size = new Size(646, 29), ForeColor = Color.DimGray, AutoEllipsis = true };
            attachmentLabel = new Label { Location = new Point(26, 201), AutoSize = true };
            string source = SettingsSourcePath();
            string currentAttachmentRoot = CurrentAttachmentRoot(ReadSettings(source));
            string currentParent = Path.GetDirectoryName(currentAttachmentRoot);
            if (string.Equals(Path.GetFileName(currentParent), ProductName, StringComparison.OrdinalIgnoreCase) || string.Equals(Path.GetFileName(currentParent), "LitIsle", StringComparison.OrdinalIgnoreCase)) currentParent = Path.GetDirectoryName(currentParent);
            if (source == null || !Directory.Exists(currentAttachmentRoot)) currentParent = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            attachmentParent = new TextBox { Text = currentParent, Location = new Point(26, 227), Size = new Size(520, 27) };
            browseAttachment = new Button { Location = new Point(559, 225), Size = new Size(113, 29) };
            browseAttachment.Click += delegate { BrowseForFolder(attachmentParent, Tr("选择附件保存位置", "Choose the attachment location")); };
            filesPreview = new Label { Location = new Point(26, 260), Size = new Size(646, 29), ForeColor = Color.DimGray, AutoEllipsis = true };
            programPath.TextChanged += delegate { RefreshPreviews(); };
            attachmentParent.TextChanged += delegate { RefreshPreviews(); };
            status = new Label { Location = new Point(26, 311), Size = new Size(520, 50), ForeColor = Color.DimGray };
            install = new Button { Location = new Point(559, 367), Size = new Size(113, 34) };
            install.Click += delegate { RunInstall(); };
            Controls.Add(titleLabel); Controls.Add(languageBox); Controls.Add(detail); Controls.Add(programLabel); Controls.Add(programPath); Controls.Add(browseProgram); Controls.Add(programPreview);
            Controls.Add(attachmentLabel); Controls.Add(attachmentParent); Controls.Add(browseAttachment); Controls.Add(filesPreview); Controls.Add(status); Controls.Add(install);
            languageBox.SelectedIndexChanged += delegate { EnglishUi = languageBox.SelectedIndex == 1; ApplyLanguage(); };
            languageBox.SelectedIndex = 0;
        }
        private void ApplyLanguage()
        {
            Text = Tr("LitCab安装程序", "LitCab Setup");
            titleLabel.Text = DisplayName;
            detail.Text = Tr("适用于 Windows 10 和 Windows 11。请选择程序与附件的父文件夹。", "For Windows 10 and 11. Choose parent folders for the program and attachments.");
            programLabel.Text = Tr("程序安装位置（父文件夹）", "Program location (parent folder)");
            attachmentLabel.Text = Tr("附件保存位置（父文件夹）", "Attachment location (parent folder)");
            browseProgram.Text = browseAttachment.Text = Tr("浏览…", "Browse...");
            status.Text = Tr("现有附件会迁移到新位置；文献和设置不会写入安装包。", "Existing attachments will be moved; your library and settings are not included in setup.");
            install.Text = Tr("安装", "Install");
            RefreshPreviews();
        }
        private void BrowseForFolder(TextBox box, string description)
        {
            using (var picker = new FolderBrowserDialog())
            {
                picker.Description = description;
                picker.ShowNewFolderButton = true;
                if (Directory.Exists(box.Text)) picker.SelectedPath = box.Text;
                if (picker.ShowDialog(this) == DialogResult.OK) box.Text = picker.SelectedPath;
            }
        }
        private void RefreshPreviews()
        {
            try { programPreview.Text = Tr("实际程序目录：", "Program folder: ") + ProductFolder(programPath.Text); }
            catch { programPreview.Text = Tr("实际程序目录：请选择有效文件夹", "Program folder: choose a valid folder"); }
            try { filesPreview.Text = Tr("实际附件目录：", "Attachment folder: ") + Path.Combine(ProductFolder(attachmentParent.Text), "files"); }
            catch { filesPreview.Text = Tr("实际附件目录：请选择有效文件夹", "Attachment folder: choose a valid folder"); }
        }
        private void RunInstall()
        {
            install.Enabled = false;
            status.Text = Tr("正在安装…", "Installing...");
            Application.DoEvents();
            try
            {
                string warning = Install(programPath.Text, attachmentParent.Text);
                string message = Tr("安装完成。桌面已创建“LitCab”快捷方式。卸载程序位于安装目录中的 Uninstall.exe。", "Installation complete. A LitCab shortcut is on the desktop. Uninstall.exe is in the program folder.");
                if (!string.IsNullOrEmpty(warning)) message += Environment.NewLine + Environment.NewLine + warning;
                MessageBox.Show(message, DisplayName, MessageBoxButtons.OK, string.IsNullOrEmpty(warning) ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
                Close();
            }
            catch (OperationCanceledException)
            {
                status.Text = Tr("安装已取消，文件未迁移。", "Installation canceled; no attachments were moved.");
                install.Enabled = true;
            }
            catch (Exception error)
            {
                status.Text = Tr("安装未完成。", "Installation did not finish.");
                MessageBox.Show(Tr("安装失败：", "Installation failed: ") + error.Message, DisplayName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                install.Enabled = true;
            }
        }
    }
}
