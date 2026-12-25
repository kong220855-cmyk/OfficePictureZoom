using System;
using System.IO;
using System.Linq;
using System.Reflection;
using Microsoft.Win32;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Collections.Generic;

[assembly:AssemblyVersion("1.2.1.0")]
[assembly:AssemblyTitle("Office 图片放大 · 安装与管理")]
namespace OfficePictureZoom.Setup
{
    internal static class Installer
    {
        internal static readonly string[] Hosts = { "Word", "Excel", "PowerPoint" };
        // This owner ID and mutex are shared with earlier installers, even though
        // each release has a distinct COM identity and independent runtime files.
        private const string Owner = "{E04109B9-5C1A-4E48-A1F1-5500A0F25810}";
        private const string Marker = "OfficePictureZoom.Owner";
        private const string ClassName = "OfficePictureZoom.Connect";
        private static readonly RegistryKey User = Registry.CurrentUser;
        private static readonly string Folder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficePictureZoom");
        private static string FilePath(string name) { return Path.Combine(Folder, name); }

        private sealed class Release
        {
            internal readonly string Prog, ClassId, Dll, Viewer;
            internal string ClassKey { get { return @"Software\Classes\CLSID\" + ClassId; } }
            internal string ProgramKey { get { return @"Software\Classes\" + Prog; } }
            internal string Addin(string host) { return @"Software\Microsoft\Office\" + host + @"\Addins\" + Prog; }
            internal IEnumerable<string> Keys { get { return Hosts.Select(Addin).Concat(new[] { ProgramKey, ClassKey }); } }

            internal Release(string prog, string classId, string dll, string viewer)
            {
                Prog = prog;
                ClassId = classId;
                Dll = dll;
                Viewer = viewer;
            }
        }

        private static readonly Release Current = new Release("Local.OfficePictureZoom.121",
            "{D841FA9B-8718-4241-8F66-0C096CE1B7B1}", "OfficePictureZoom.AddIn.v121.dll", "OfficePictureZoom.Viewer.v12.exe");
        private static readonly Release[] Previous = {
            new Release("Local.OfficePictureZoom.12", "{D93640F4-527C-495C-A81E-B8E4B229F20C}",
                        "OfficePictureZoom.AddIn.v12.dll", "OfficePictureZoom.Viewer.v12.exe"),
            new Release("Local.OfficePictureZoom.11", "{5C29CC5A-6B4D-43D6-8F00-E2964AFFD3E5}",
                        "OfficePictureZoom.AddIn.v11.dll", "OfficePictureZoom.Viewer.exe"),
            new Release("Local.OfficePictureZoom", Owner, "OfficePictureZoom.AddIn.dll", "OfficePictureZoom.Viewer.exe")
        };
        private static readonly Release[] Releases = new[] { Current }.Concat(Previous).ToArray();
        private static readonly string[] Files = Releases.SelectMany(r => new[] { r.Dll, r.Viewer }).Distinct().ToArray();

        internal static bool Enabled(string host)
        {
            foreach (var release in Releases)
                using (var sub = User.OpenSubKey(release.Addin(host)))
                    if (IsOurs(sub)) return object.Equals(sub.GetValue("LoadBehavior"), 3);
            return false;
        }

        private static bool IsOurs(RegistryKey key)
        {
            return key != null && object.Equals(key.GetValue(Marker), Owner);
        }

        private static void ValidateOwnership()
        {
            foreach (string path in Releases.SelectMany(r => r.Keys))
            {
                using (var key = User.OpenSubKey(path))
                    if (key != null && !IsOurs(key))
                        throw new IOException("发现其他组件使用同名注册项。已停止操作。\n" + path);
                using (var machine = Registry.LocalMachine.OpenSubKey(path))
                    if (machine != null) throw new IOException("发现系统级同名组件。已停止操作。\n" + path);
            }

            if (!Directory.Exists(Folder)) return;
            foreach (string path in Files.Select(FilePath).Concat(new[] { Folder, FilePath("owner.txt") }))
            {
                FileAttributes attr;
                try { attr = File.GetAttributes(path); }
                catch (FileNotFoundException) { continue; }
                if ((attr & FileAttributes.ReparsePoint) != 0 ||
                    (path != Folder && (attr & FileAttributes.Directory) != 0))
                    throw new IOException("安装位置存在同名目录或重定向，已停止操作。\n" + path);
            }
            var marker = FilePath("owner.txt");
            if (!File.Exists(marker) || new FileInfo(marker).Length != Owner.Length || File.ReadAllText(marker) != Owner)
                throw new IOException("同名目录不属于本插件，未改动该目录。\n" + Folder);
            foreach (var file in Files.Where(name => File.Exists(FilePath(name))))
                if (!MatchesPayload(FilePath(file), file))
                    throw new IOException("安装目录内存在其他程序的同名文件，已停止操作。\n" + file);
        }

        private static bool MatchesPayload(string path, string name)
        {
            // The COM DLL and earlier viewers are managed. The 1.2 viewer is a
            // native Rust executable. Inspect its PE headers without loading it.
            if (name != Current.Viewer)
                return string.Equals(AssemblyName.GetAssemblyName(path).Name,
                                     Path.GetFileNameWithoutExtension(name), StringComparison.OrdinalIgnoreCase);

            using (var reader = new BinaryReader(File.OpenRead(path)))
            {
                var file = reader.BaseStream;
                if (file.Length < 64 || reader.ReadUInt16() != 0x5a4d) return false; // MZ
                file.Position = 0x3c;
                long nt = reader.ReadUInt32();
                if (nt < 64 || nt > file.Length - 24) return false;
                file.Position = nt;
                if (reader.ReadUInt32() != 0x4550 || reader.ReadUInt16() != 0x8664) return false; // PE, AMD64
                int sections = reader.ReadUInt16();
                file.Position = nt + 20;
                int optional = reader.ReadUInt16(), flags = reader.ReadUInt16();
                if (sections < 1 || (flags & 0x2002) != 2 || optional < 240 ||
                    nt + 24 + optional + 40L * sections > file.Length ||
                    reader.ReadUInt16() != 0x20b) return false; // executable, not DLL, PE32+
                file.Position = nt + 24 + 112 + 14 * 8; // CLR data directory in a PE32+ image
                return reader.ReadUInt64() == 0;
            }
        }

        // Roll back only changes made by this invocation. Preserve original value
        // kinds, disabled states and subkeys, including older COM server versions.
        private sealed class Changes
        {
            private readonly Stack<Action> undo = new Stack<Action>();
            private readonly List<string> backups = new List<string>();

            private static Action<RegistryKey> Snapshot(RegistryKey key)
            {
                var restore = new List<Action<RegistryKey>>();
                foreach (string name in key.GetValueNames())
                {
                    var kind = key.GetValueKind(name);
                    object value = key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                    restore.Add(k => k.SetValue(name, value, kind));
                }
                foreach (string name in key.GetSubKeyNames())
                {
                    using (var child = key.OpenSubKey(name))
                    {
                        var nested = Snapshot(child);
                        restore.Add(k => { using (var sub = k.CreateSubKey(name)) nested(sub); });
                    }
                }
                return k => { foreach (var action in restore) action(k); };
            }

            private static void RemoveOwned(string path)
            {
                using (var key = User.OpenSubKey(path))
                {
                    if (key == null) return;
                    if (!IsOurs(key)) throw new IOException("注册项归属已更改。\n" + path);
                }
                User.DeleteSubKeyTree(path, false);
            }

            internal void Edit(string path, Action<RegistryKey> write)
            {
                Action<RegistryKey> restore = null;
                using (var key = User.OpenSubKey(path))
                {
                    if (key == null && write == null) return;
                    if (key != null)
                    {
                        if (!IsOurs(key)) throw new IOException("注册项归属已更改。\n" + path);
                        restore = Snapshot(key);
                    }
                }
                undo.Push(() => {
                    RemoveOwned(path);
                    if (restore != null) using (var key = User.CreateSubKey(path)) restore(key);
                });
                if (write == null) { RemoveOwned(path); return; }
                using (var key = User.CreateSubKey(path))
                {
                    key.SetValue(Marker, Owner);
                    write(key);
                }
            }

            internal void EnsureFolder()
            {
                if (Directory.Exists(Folder)) return;
                Directory.CreateDirectory(Folder);
                string marker = FilePath("owner.txt");
                using (var stream = new FileStream(marker, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    undo.Push(() => {
                        File.Delete(marker);
                        if (Directory.GetFileSystemEntries(Folder).Length == 0) Directory.Delete(Folder);
                    });
                    byte[] bytes = System.Text.Encoding.ASCII.GetBytes(Owner);
                    stream.Write(bytes, 0, bytes.Length);
                }
            }

            private static bool SameFile(string path, Stream source)
            {
                using (var file = File.OpenRead(path))
                {
                    if (source.Length != file.Length) return false;
                    var a = new byte[8192];
                    var b = new byte[a.Length];
                    int n;
                    while ((n = source.Read(a, 0, a.Length)) > 0)
                    {
                        if (file.Read(b, 0, n) != n) return false;
                        for (int i = 0; i < n; i++) if (a[i] != b[i]) return false;
                    }
                    return true;
                }
            }

            internal void InstallFile(string name)
            {
                string path = FilePath(name);
                bool exists = File.Exists(path);
                using (var source = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
                {
                    if (source == null) throw new IOException("缺少安装文件 " + name);
                    if (exists && SameFile(path, source)) return;
                    source.Position = 0;
                    string tmp = FilePath(Guid.NewGuid().ToString("N") + ".tmp");
                    try
                    {
                        using (var target = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                            source.CopyTo(target, 16384);
                        if (!MatchesPayload(tmp, name))
                            throw new IOException("安装文件与预期版本不符。\n" + name);
                        if (exists)
                        {
                            string backup = tmp + ".bak";
                            File.Replace(tmp, path, backup);
                            backups.Add(backup);
                            undo.Push(() => File.Replace(backup, path, null));
                        }
                        else
                        {
                            File.Move(tmp, path);
                            undo.Push(() => File.Delete(path));
                        }
                    }
                    finally { if (File.Exists(tmp)) File.Delete(tmp); }
                }
            }

            internal void Revert(Exception failure)
            {
                var errors = new List<Exception> { failure };
                while (undo.Count != 0)
                    try { undo.Pop()(); } catch (Exception e) { errors.Add(e); }
                if (errors.Count > 1)
                    throw new AggregateException("安装未完成，部分更改未能还原。请关闭相关应用后重试。", errors);
            }

            internal void Finish()
            {
                foreach (string backup in backups) TryDelete(backup);
            }
        }

        private static void Register(Changes changes, string[] selected)
        {
            string dll = FilePath(Current.Dll);
            var identity = AssemblyName.GetAssemblyName(dll);
            changes.Edit(Current.ClassKey, k => {
                k.SetValue("", ClassName);
                using (var p = k.CreateSubKey("ProgID")) p.SetValue("", Current.Prog);
                using (var server = k.CreateSubKey("InprocServer32"))
                {
                    server.SetValue("", "mscoree.dll");
                    server.SetValue("ThreadingModel", "Both");
                    server.SetValue("Class", ClassName);
                    server.SetValue("Assembly", identity.FullName);
                    server.SetValue("RuntimeVersion", "v4.0.30319");
                    server.SetValue("CodeBase", new Uri(dll).AbsoluteUri);
                }
            });
            changes.Edit(Current.ProgramKey, k => {
                k.SetValue("", ClassName);
                using (var cls = k.CreateSubKey("CLSID")) cls.SetValue("", Current.ClassId);
            });
            // Retire prior load entries before enabling the replacement. Never
            // close Office or unload an assembly in an existing process here.
            foreach (var old in Previous)
                foreach (var path in old.Keys) changes.Edit(path, null);
            foreach (var host in Hosts)
            {
                string path = Current.Addin(host);
                if (!selected.Contains(host)) { changes.Edit(path, null); continue; }
                changes.Edit(path, k => {
                    k.SetValue("FriendlyName", "图片放大 (Office Picture Zoom)");
                    k.SetValue("Description", "双击普通图片在独立窗口查看。按住 Shift 双击保留原操作。");
                    k.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
                    k.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                });
            }
        }

        internal static void Apply(IEnumerable<string> selected)
        {
            using (var mutex = new System.Threading.Mutex(false, @"Local\OfficePictureZoom." + Owner))
            {
                bool locked;
                try { locked = mutex.WaitOne(0); } catch (System.Threading.AbandonedMutexException) { locked = true; }
                if (!locked) throw new IOException("另一个安装程序正在运行。");
                try { Change(selected.Distinct().ToArray()); }
                finally { mutex.ReleaseMutex(); }
            }
        }

        private static void Change(string[] selected)
        {
            if (selected.Except(Hosts).Any()) throw new ArgumentException("无效的 Office 应用。");
            ValidateOwnership();
            bool remove = selected.Length == 0;
            var changes = new Changes();
            try
            {
                if (remove)
                {
                    foreach (var release in Releases)
                        foreach (var path in release.Keys) changes.Edit(path, null);
                }
                else
                {
                    var platform = Registry.GetValue(
                        @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\Configuration", "Platform", "");
                    if (!Environment.Is64BitProcess || object.Equals(platform, "x86"))
                        throw new IOException("此安装包适用于 64 位桌面版 Microsoft Office。");
                    changes.EnsureFolder();
                    changes.InstallFile(Current.Dll);
                    changes.InstallFile(Current.Viewer);
                    Register(changes, selected);
                }
            }
            catch (Exception e) { changes.Revert(e); throw; }

            changes.Finish();
            if (remove) CleanFiles();
            else
            {
                // Keep the matching viewer while an old DLL is locked by Word.
                foreach (var old in Previous) TryDelete(FilePath(old.Dll));
                foreach (var viewer in Previous.Select(r => r.Viewer).Distinct().Where(v => v != Current.Viewer))
                    if (!Previous.Any(r => r.Viewer == viewer && File.Exists(FilePath(r.Dll))))
                        TryDelete(FilePath(viewer));
            }
        }

        private static void TryDelete(string path)
        {
            try { File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        private static void CleanFiles()
        {
            if (!Directory.Exists(Folder)) return;
            // Keep the marker for retries if any process still holds a file.
            foreach (var file in Files) TryDelete(FilePath(file));
            if (Files.Any(name => File.Exists(FilePath(name))))
                throw new IOException("加载项已注销。请关闭 Office 和预览窗口后再次点击卸载，清理占用中的文件。");
            File.Delete(FilePath("owner.txt"));
            if (Directory.GetFileSystemEntries(Folder).Length == 0) Directory.Delete(Folder);
        }
    }

    internal sealed class Manager : Form
    {
        private readonly CheckBox[] boxes = new CheckBox[3];
        internal Manager()
        {
            Text = "Office 图片放大";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            ShowIcon = false;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96, 96);
            BackColor = Color.White;
            ForeColor = Color.FromArgb(26, 43, 66);
            Font = new Font("Microsoft YaHei UI", 10);
            ClientSize = new Size(496, 351);
            AddLabel("双击图片，在独立窗口中放大", 21, 17, 450, 38, 15, true);
            AddLabel("选择要启用的应用。设置仅对当前 Windows 账户生效。", 23, 65, 456, 30, 10, false);
            bool first = !Installer.Hosts.Any(Installer.Enabled);
            string[] hints = { "支持内嵌和浮动图片", "支持普通浮动图片，保留原操作", "支持编辑视图中的普通图片" };
            for (int i = 0; i < boxes.Length; i++)
            {
                string host = Installer.Hosts[i];
                var box = boxes[i] = new CheckBox { Text = host, Checked = first ? i == 0 : Installer.Enabled(host) };
                box.SetBounds(28, 103 + i * 38, 132, 31);
                Controls.Add(box);
                AddLabel(hints[i], 168, 104 + i * 38, 307, 29, 9.5f, false);
            }
            AddLabel("按住 Shift 双击可使用原操作。保存工作后重新打开相应应用即可生效。", 23, 224, 450, 50, 9.5f, false);
            var apply = new Button { Text = "应用设置", BackColor = Color.FromArgb(28, 91, 164), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            apply.SetBounds(358, 286, 111, 40);
            apply.Click += delegate { Save(false); };
            var remove = new Button { Text = "全部卸载", FlatStyle = FlatStyle.Flat };
            remove.SetBounds(24, 286, 108, 40);
            remove.Click += delegate { Save(true); };
            Controls.AddRange(new Control[] { apply, remove });
            AcceptButton = apply;
        }

        private void AddLabel(string value, int x, int y, int w, int h, float size, bool bold)
        {
            var label = new Label { Text = value, TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font(Font.FontFamily, size, bold ? FontStyle.Bold : FontStyle.Regular) };
            label.SetBounds(x, y, w, h);
            Controls.Add(label);
        }

        private void Save(bool remove)
        {
            var chosen = boxes.Where(b => b.Checked).Select(b => b.Text).ToArray();
            if (!remove && chosen.Length == 0) { MessageBox.Show(this, "请勾选应用或点击“全部卸载”。"); return; }
            if (remove && MessageBox.Show(this, "从当前账户卸载图片放大插件？", Text,
                MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;
            try
            {
                Installer.Apply(remove ? new string[0] : chosen);
                MessageBox.Show(this, remove ? "插件已卸载。" : "已启用 " + string.Join("、", chosen) +
                    "。如果应用正在运行，请保存工作并重新打开。", Text);
                Close();
            }
            catch (Exception e) { MessageBox.Show(this, e.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
        [STAThread] private static int Main(string[] args)
        {
            try
            {
                if (args.Length == 1 && args[0] == "--uninstall") Installer.Apply(new string[0]);
                else if (args.Length > 1 && args[0] == "--enable") Installer.Apply(args.Skip(1));
                else if (args.Length == 0)
                {
                    SetProcessDPIAware();
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    Application.Run(new Manager());
                }
                else return 2;
                return 0;
            }
            catch (Exception ex)
            {
                if (args.Length == 0) MessageBox.Show(ex.Message, "Office 图片放大");
                else Console.Error.WriteLine(ex.Message);
                return 1;
            }
        }
    }
}




