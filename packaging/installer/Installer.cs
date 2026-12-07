using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace LabNoteSetup
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            bool silent = false;
            bool noLaunch = false;
            bool noShortcuts = false;
            string dir = null;
            foreach (string a in args)
            {
                if (a.Equals("/S", StringComparison.OrdinalIgnoreCase)) silent = true;
                else if (a.Equals("/NOLAUNCH", StringComparison.OrdinalIgnoreCase)) noLaunch = true;
                else if (a.Equals("/NOSHORTCUTS", StringComparison.OrdinalIgnoreCase)) noShortcuts = true;
                else if (a.StartsWith("/DIR=", StringComparison.OrdinalIgnoreCase)) dir = a.Substring(5).Trim('"');
            }
            if (silent)
            {
                try
                {
                    Installer.Install(dir, null, !noShortcuts);
                    Environment.Exit(0);
                }
                catch (Exception ex)
                {
                    try { File.WriteAllText(Path.Combine(Path.GetTempPath(), "LabNote-install-error.log"), ex.ToString()); }
                    catch { }
                    Environment.Exit(1);
                }
                return;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            if (IsElevated())
            {
                DialogResult r = MessageBox.Show(
                    "检测到安装程序以管理员身份运行。\n\n" +
                    "LabNote 安装到当前用户目录，不需要管理员权限；管理员运行会让浏览器继承管理员令牌，" +
                    "可能出现“Edge 现有实例以提升的权限运行”的提示。\n\n" +
                    "建议退出后，直接双击安装包运行。仍要继续吗？",
                    "LabNote 安装程序", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (r != DialogResult.Yes) return;
            }
            Application.Run(new SetupForm(dir, noLaunch));
        }

        static bool IsElevated()
        {
            try
            {
                using (WindowsIdentity id = WindowsIdentity.GetCurrent())
                {
                    WindowsPrincipal p = new WindowsPrincipal(id);
                    return p.IsInRole(WindowsBuiltInRole.Administrator);
                }
            }
            catch { return false; }
        }
    }

    static class Installer
    {
        public static string DefaultDir
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LabNote"); }
        }

        public static void Install(string dest, Action<int, string> progress, bool shortcuts)
        {
            if (string.IsNullOrWhiteSpace(dest)) dest = DefaultDir;
            dest = Path.GetFullPath(dest);
            Directory.CreateDirectory(dest);
            Assembly asm = Assembly.GetExecutingAssembly();
            Stream stream = asm.GetManifestResourceStream("payload.zip");
            if (stream == null)
            {
                foreach (string name in asm.GetManifestResourceNames())
                    if (name.EndsWith("payload.zip", StringComparison.OrdinalIgnoreCase))
                        stream = asm.GetManifestResourceStream(name);
            }
            if (stream == null) throw new InvalidOperationException("安装包缺少 payload.zip 资源。");
            int total;
            using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                total = zip.Entries.Count;
                int done = 0;
                foreach (ZipArchiveEntry entry in zip.Entries)
                {
                    string target = Path.Combine(dest, entry.FullName.Replace('/', Path.DirectorySeparatorChar));
                    if (entry.FullName.EndsWith("/"))
                    {
                        Directory.CreateDirectory(target);
                    }
                    else
                    {
                        Directory.CreateDirectory(Path.GetDirectoryName(target));
                        entry.ExtractToFile(target, true);
                    }
                    done++;
                    if (progress != null && (done % 10 == 0 || done == total))
                        progress((int)(done * 100.0 / total), "正在写入 " + entry.Name);
                }
            }
            Directory.CreateDirectory(Path.Combine(dest, "data"));
            if (shortcuts) CreateShortcuts(dest);
            if (progress != null) progress(100, "安装完成");
        }

        static void CreateShortcuts(string dest)
        {
            try
            {
                string bat = Path.Combine(dest, "LabNote.exe");
                string icon = Path.Combine(dest, "labnote.ico");
                string ps = "$ws=New-Object -ComObject WScript.Shell; " +
                    "$p='" + bat.Replace("'", "''") + "'; " +
                    "$i='" + icon.Replace("'", "''") + "'; " +
                    "$d=[IO.Path]::GetDirectoryName($p); " +
                    "$s=$ws.CreateShortcut([IO.Path]::Combine([Environment]::GetFolderPath('Desktop'),'LabNote.lnk')); " +
                    "$s.TargetPath=$p; $s.WorkingDirectory=$d; $s.IconLocation=$i; $s.Description='LabNote 本地实验工作台'; $s.Save(); " +
                    "$s3=$ws.CreateShortcut([IO.Path]::Combine([Environment]::GetFolderPath('Desktop'),'LabNote 演示模式.lnk')); " +
                    "$s3.TargetPath=$p; $s3.Arguments='--demo'; $s3.WorkingDirectory=$d; $s3.IconLocation=$i; $s3.Description='LabNote 演示模式'; $s3.Save(); " +
                    "$m=[IO.Path]::Combine([Environment]::GetFolderPath('Programs'),'LabNote'); " +
                    "[IO.Directory]::CreateDirectory($m) | Out-Null; " +
                    "$s2=$ws.CreateShortcut([IO.Path]::Combine($m,'LabNote.lnk')); " +
                    "$s2.TargetPath=$p; $s2.WorkingDirectory=$d; $s2.IconLocation=$i; $s2.Description='LabNote 本地实验工作台'; $s2.Save()";
                ProcessStartInfo psi = new ProcessStartInfo("powershell.exe",
                    "-NoProfile -ExecutionPolicy Bypass -Command \"" + ps.Replace("\"", "\\\"") + "\"");
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.WindowStyle = ProcessWindowStyle.Hidden;
                Process p = Process.Start(psi);
                if (p != null) p.WaitForExit(15000);
            }
            catch
            {
                // 快捷方式失败不阻断安装；用户仍可从安装目录启动
            }
        }

        public static void Launch(string dest)
        {
            string exe = Path.Combine(dest, "LabNote.exe");
            if (!File.Exists(exe)) exe = Path.Combine(dest, "start-labnote.bat");
            if (!File.Exists(exe)) throw new FileNotFoundException("找不到 LabNote 启动器", exe);
            bool elevated = false;
            try
            {
                using (WindowsIdentity id = WindowsIdentity.GetCurrent())
                    elevated = new WindowsPrincipal(id).IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch { }
            if (elevated)
            {
                // 用普通权限的 Explorer 启动，避免服务/浏览器继承管理员令牌
                Process.Start(new ProcessStartInfo("explorer.exe", "\"" + exe + "\"")
                {
                    UseShellExecute = true
                });
            }
            else
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = exe,
                    WorkingDirectory = dest,
                    UseShellExecute = true
                });
            }
        }
    }

    class SetupForm : Form
    {
        readonly string initialDir;
        readonly bool noLaunch;
        TextBox pathBox;
        CheckBox shortcutBox;
        CheckBox launchBox;
        Button installBtn;
        ProgressBar bar;
        Label status;

        public SetupForm(string dir, bool noLaunch)
        {
            this.initialDir = string.IsNullOrWhiteSpace(dir) ? Installer.DefaultDir : dir;
            this.noLaunch = noLaunch;
            Text = "LabNote 安装程序";
            ClientSize = new Size(720, 520);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            Font = new Font("Microsoft YaHei UI", 9F);
            Icon = LoadIcon("labnote.ico");

            PictureBox cover = new PictureBox();
            cover.Image = LoadImage("cover.png");
            cover.SizeMode = PictureBoxSizeMode.Zoom;
            cover.SetBounds(0, 0, 720, 230);
            Controls.Add(cover);

            Label title = new Label();
            title.Text = "LabNote 本地实验工作台";
            title.Font = new Font("Microsoft YaHei UI", 15F, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(15, 118, 110);
            title.SetBounds(34, 250, 500, 34);
            Controls.Add(title);

            Label sub = new Label();
            sub.Text = "安装包已内置 Python 运行时；数据保存在本机 data 文件夹，手机和电脑均可通过浏览器访问。";
            sub.ForeColor = Color.FromArgb(85, 95, 95);
            sub.SetBounds(36, 288, 650, 40);
            Controls.Add(sub);

            Label l1 = new Label();
            l1.Text = "安装位置";
            l1.SetBounds(36, 336, 80, 24);
            Controls.Add(l1);

            pathBox = new TextBox();
            pathBox.Text = this.initialDir;
            pathBox.SetBounds(36, 362, 550, 28);
            Controls.Add(pathBox);

            Button browse = new Button();
            browse.Text = "浏览…";
            browse.SetBounds(596, 360, 88, 30);
            browse.Click += delegate
            {
                using (FolderBrowserDialog d = new FolderBrowserDialog())
                {
                    d.Description = "选择 LabNote 安装目录";
                    if (Directory.Exists(pathBox.Text)) d.SelectedPath = pathBox.Text;
                    if (d.ShowDialog(this) == DialogResult.OK) pathBox.Text = d.SelectedPath;
                }
            };
            Controls.Add(browse);

            shortcutBox = new CheckBox();
            shortcutBox.Text = "创建桌面与开始菜单快捷方式";
            shortcutBox.Checked = true;
            shortcutBox.SetBounds(36, 402, 300, 24);
            Controls.Add(shortcutBox);

            launchBox = new CheckBox();
            launchBox.Text = "安装完成后启动 LabNote";
            launchBox.Checked = !noLaunch;
            launchBox.SetBounds(360, 402, 300, 24);
            Controls.Add(launchBox);

            bar = new ProgressBar();
            bar.SetBounds(36, 436, 480, 18);
            bar.Minimum = 0; bar.Maximum = 100;
            Controls.Add(bar);

            status = new Label();
            status.Text = "准备就绪";
            status.ForeColor = Color.FromArgb(85, 95, 95);
            status.SetBounds(36, 460, 480, 24);
            Controls.Add(status);

            installBtn = new Button();
            installBtn.Text = "开始安装";
            installBtn.SetBounds(532, 440, 152, 42);
            installBtn.BackColor = Color.FromArgb(15, 118, 110);
            installBtn.ForeColor = Color.White;
            installBtn.FlatStyle = FlatStyle.Flat;
            installBtn.FlatAppearance.BorderSize = 0;
            installBtn.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            installBtn.Click += delegate { StartInstall(); };
            Controls.Add(installBtn);

            Label note = new Label();
            note.Text = "提示：若被安全软件提示，请先核对下载来源与 SHA256，确认可信后再继续；无法确认时请停止运行。";
            note.ForeColor = Color.FromArgb(130, 130, 130);
            note.SetBounds(36, 488, 650, 22);
            Controls.Add(note);
        }

        static Image LoadImage(string name)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            Stream s = asm.GetManifestResourceStream(name);
            if (s == null)
            {
                foreach (string n in asm.GetManifestResourceNames())
                    if (n.EndsWith(name, StringComparison.OrdinalIgnoreCase)) { s = asm.GetManifestResourceStream(n); break; }
            }
            return s == null ? null : Image.FromStream(s);
        }

        static Icon LoadIcon(string name)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            Stream s = asm.GetManifestResourceStream(name);
            if (s == null)
            {
                foreach (string n in asm.GetManifestResourceNames())
                    if (n.EndsWith(name, StringComparison.OrdinalIgnoreCase)) { s = asm.GetManifestResourceStream(n); break; }
            }
            return s == null ? null : new Icon(s);
        }

        void StartInstall()
        {
            string dest = (pathBox.Text ?? "").Trim();
            if (dest.Length == 0)
            {
                MessageBox.Show(this, "请先选择安装位置。", "LabNote", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try { dest = Path.GetFullPath(dest); }
            catch (Exception ex)
            {
                MessageBox.Show(this, "安装位置无效：" + ex.Message, "LabNote", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            bool hadData = File.Exists(Path.Combine(dest, "data", "lab.db"));
            if (hadData)
            {
                if (MessageBox.Show(this, "检测到该位置已有 LabNote 数据。\n继续安装将覆盖程序文件，但保留 data 数据。是否继续？",
                    "LabNote", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            }
            installBtn.Enabled = false;
            shortcutBox.Enabled = false;
            launchBox.Enabled = false;
            pathBox.Enabled = false;
            bar.Value = 0;
            status.Text = "正在安装…";

            Thread t = new Thread(delegate()
            {
                try
                {
                    Installer.Install(dest, delegate(int pct, string msg)
                    {
                        try
                        {
                            BeginInvoke(new Action(delegate
                            {
                                bar.Value = Math.Max(0, Math.Min(100, pct));
                                status.Text = msg;
                            }));
                        }
                        catch { }
                    }, shortcutBox.Checked);
                    if (!shortcutBox.Checked)
                    {
                        // 不创建快捷方式的情况：删除已创建项由用户自行处理，避免误删
                    }
                    BeginInvoke(new Action(delegate
                    {
                        status.Text = "安装完成";
                        installBtn.Text = "已完成";
                        installBtn.BackColor = Color.FromArgb(80, 120, 115);
                        if (launchBox.Checked)
                        {
                            try { Installer.Launch(dest); }
                            catch (Exception ex)
                            {
                                MessageBox.Show(this, "安装已完成，但启动失败：\n" + ex.Message +
                                    "\n请到安装目录双击 start-labnote.bat。", "LabNote",
                                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                        }
                        Close();
                    }));
                }
                catch (Exception ex)
                {
                    try
                    {
                        BeginInvoke(new Action(delegate
                        {
                            installBtn.Enabled = true;
                            shortcutBox.Enabled = true;
                            launchBox.Enabled = true;
                            pathBox.Enabled = true;
                            status.Text = "安装失败";
                            MessageBox.Show(this, "安装失败：\n" + ex.Message + "\n\n可尝试改用便携包解压运行。",
                                "LabNote", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }));
                    }
                    catch { }
                }
            });
            t.IsBackground = true;
            t.Start();
        }
    }
}
