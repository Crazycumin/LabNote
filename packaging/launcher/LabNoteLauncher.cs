using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace LabNoteLauncher
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                new LauncherApp(args).Run();
            }
            catch (Exception ex)
            {
                try { File.AppendAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "data", "launcher.log"),
                    DateTime.Now.ToString("s") + " FATAL " + ex + Environment.NewLine); } catch { }
                MessageBox.Show("LabNote 启动失败：\n" + ex.Message, "LabNote",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    class LauncherApp
    {
        readonly string root;
        readonly bool demoMode;
        string baseUrl;
        Process server;
        NotifyIcon tray;

        public LauncherApp(string[] args)
        {
            root = AppDomain.CurrentDomain.BaseDirectory;
            demoMode = Array.Exists(args, a => a.Equals("--demo", StringComparison.OrdinalIgnoreCase));
        }

        public void Run()
        {
            Trace("run start");
            // 每次启动使用随机回环端口，避免本机其他进程抢先占用固定 8765 冒充服务。
            baseUrl = "http://127.0.0.1:" + PickFreePort();
            bool needsSetup;
            bool running = CheckStatus(out needsSetup);
            Trace("status running=" + running + " needs=" + needsSetup);
            if (running)
            {
                if (needsSetup && !ShowSetup()) return;
                OpenBrowser();
                return;
            }
            StartServer();
            Trace("server started pid=" + (server == null ? 0 : server.Id));
            if (!WaitForServer(20, out needsSetup))
            {
                StopServer();
                MessageBox.Show("LabNote 服务未能启动。\n\n日志：" + LogPath + "\n\n" +
                    "可尝试重新安装，或改用 start-labnote.bat 启动。", "LabNote",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Trace("wait ok needs=" + needsSetup);            if (needsSetup && !ShowSetup())
            {
                StopServer();
                return;
            }
            OpenBrowser();
            Trace("browser opened");
            CreateTray();
            Application.Run();
        }

        bool ShowSetup()
        {
            using (SetupForm f = new SetupForm(baseUrl))
                return f.ShowDialog() == DialogResult.OK;
        }

        static int PickFreePort()
        {
            TcpListener l = new TcpListener(IPAddress.Loopback, 0);
            l.Start();
            int port = ((IPEndPoint)l.LocalEndpoint).Port;
            l.Stop();
            return port;
        }

        string LogPath
        {
            get
            {
                string d = Path.Combine(root, "data");
                Directory.CreateDirectory(d);
                return Path.Combine(d, "server.log");
            }
        }

        void Trace(string msg)
        {
            try
            {
                string d = Path.Combine(root, "data");
                Directory.CreateDirectory(d);
                File.AppendAllText(Path.Combine(d, "launcher.log"),
                    DateTime.Now.ToString("s") + " " + msg + Environment.NewLine, Encoding.UTF8);
            }
            catch { }
        }

        void Log(string line)
        {
            if (string.IsNullOrEmpty(line)) return;
            try { File.AppendAllText(LogPath, line + Environment.NewLine, Encoding.UTF8); }
            catch { }
        }

        void StartServer()
        {
            string python = Path.Combine(root, "python.exe");
            if (!File.Exists(python)) throw new FileNotFoundException("缺少 python.exe", python);
            Directory.CreateDirectory(Path.Combine(root, "data"));
            ProcessStartInfo psi;
            int port = new Uri(baseUrl).Port;
            if (demoMode)
            {
                string demoDb = Path.Combine(root, "data", "demo.db");
                bool hasDemo = File.Exists(demoDb);
                psi = new ProcessStartInfo(python,
                    (hasDemo ? "app.py" : "app.py --demo") + " --port " + port);
                psi.EnvironmentVariables["LABNOTE_DB"] = demoDb;
                psi.EnvironmentVariables["LABNOTE_DEMO_MODE"] = "1";
            }
            else
            {
                psi = new ProcessStartInfo(python, "app.py --port " + port);
            }
            psi.WorkingDirectory = root;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;
            psi.EnvironmentVariables["LABNOTE_WEB_SETUP"] = "1";
            server = new Process { StartInfo = psi };
            server.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) { Log(e.Data); };
            server.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { Log(e.Data); };
            server.Start();
            server.BeginOutputReadLine();
            server.BeginErrorReadLine();
        }

        bool WaitForServer(int seconds, out bool needsSetup)
        {
            needsSetup = false;
            for (int i = 0; i < seconds * 4; i++)
            {
                if (server != null && server.HasExited) return false;
                bool needs;
                if (CheckStatus(out needs))
                {
                    needsSetup = needs;
                    return true;
                }
                Thread.Sleep(250);
            }
            return false;
        }

        bool CheckStatus(out bool needsSetup)
        {
            needsSetup = false;
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(baseUrl + "/api/bootstrap/status");
                req.Proxy = null;
                req.Timeout = 1500;
                req.ReadWriteTimeout = 1500;
                using (WebResponse resp = req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    string text = sr.ReadToEnd();
                    needsSetup = Regex.IsMatch(text, "\"needs_setup\"\\s*:\\s*true", RegexOptions.IgnoreCase);
                    return text.IndexOf("\"ok\"", StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            catch { return false; }
        }

        void OpenBrowser()
        {
            try
            {
                // 如果用户以管理员身份运行 LabNote，直接启动浏览器会带出“Edge 现有实例权限不一致”的提示；
                // 交给普通权限的 Explorer 打开，避免浏览器继承管理员令牌。
                if (IsElevated())
                {
                    Process.Start(new ProcessStartInfo("explorer.exe", "\"" + baseUrl + "/\"")
                    {
                        UseShellExecute = true
                    });
                }
                else
                {
                    Process.Start(baseUrl + "/");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("浏览器打开失败，请手动访问 " + baseUrl + "\n" + ex.Message,
                    "LabNote", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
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

        void CreateTray()
        {
            tray = new NotifyIcon();
            tray.Text = "LabNote 正在运行";
            try
            {
                string ico = Path.Combine(root, "labnote.ico");
                tray.Icon = File.Exists(ico) ? new Icon(ico) : Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { tray.Icon = SystemIcons.Application; }
            ContextMenu menu = new ContextMenu();
            menu.MenuItems.Add("打开 LabNote", delegate { OpenBrowser(); });
            menu.MenuItems.Add("停止服务并退出", delegate { StopServer(); Application.Exit(); });
            tray.ContextMenu = menu;
            tray.DoubleClick += delegate { OpenBrowser(); };
            tray.Visible = true;
            tray.ShowBalloonTip(2000, "LabNote 已启动", "浏览器已打开；关闭浏览器不会停止服务，退出请右键托盘图标。",
                ToolTipIcon.Info);
        }

        void StopServer()
        {
            if (tray != null) { tray.Visible = false; tray.Dispose(); tray = null; }
            if (server != null)
            {
                try
                {
                    if (!server.HasExited)
                    {
                        Process.Start(new ProcessStartInfo("taskkill",
                            "/PID " + server.Id + " /T /F") { CreateNoWindow = true, UseShellExecute = false });
                    }
                }
                catch { }
                try { server.Dispose(); } catch { }
                server = null;
            }
        }
    }

    class SetupForm : Form
    {
        readonly string baseUrl;
        ComboBox role;
        TextBox email;
        TextBox name;
        TextBox pwd;
        Label status;
        Button create;
        CheckBox cbTerms;
        CheckBox cbPrivacy;
        CheckBox cbAge;

        public SetupForm(string baseUrl)
        {
            this.baseUrl = baseUrl;
            Text = "LabNote 首次设置";
            ClientSize = new Size(560, 500);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            Font = new Font("Microsoft YaHei UI", 9F);
            try { Icon = new Icon(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "labnote.ico")); } catch { }

            Label title = new Label();
            title.Text = "创建第一个账号";
            title.Font = new Font("Microsoft YaHei UI", 16F, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(15, 118, 110);
            title.SetBounds(28, 22, 400, 32);
            Controls.Add(title);

            Label tip = new Label();
            tip.Text = "选择账号类型并填写邮箱。没有导师时，学生也可以直接使用个人空间。\n" +
                "邮箱用于登录与找回密码；登录后可在设置里绑定/验证邮箱，并配置 SMTP。";
            tip.ForeColor = Color.FromArgb(85, 95, 95);
            tip.SetBounds(30, 62, 500, 42);
            Controls.Add(tip);

            Label l0 = new Label(); l0.Text = "账号类型"; l0.SetBounds(30, 118, 80, 24); Controls.Add(l0);
            role = new ComboBox();
            role.DropDownStyle = ComboBoxStyle.DropDownList;
            role.Items.Add("学生（个人空间）");
            role.Items.Add("导师（课题组）");
            role.SelectedIndex = 0;
            role.SetBounds(30, 144, 230, 28);
            Controls.Add(role);

            Label l1 = new Label(); l1.Text = "邮箱"; l1.SetBounds(280, 118, 80, 24); Controls.Add(l1);
            email = new TextBox(); email.SetBounds(280, 144, 250, 28); Controls.Add(email);

            Label l2 = new Label(); l2.Text = "显示名"; l2.SetBounds(30, 184, 80, 24); Controls.Add(l2);
            name = new TextBox(); name.SetBounds(30, 210, 230, 28); Controls.Add(name);

            Label l3 = new Label(); l3.Text = "密码（至少 6 位）"; l3.SetBounds(280, 184, 180, 24); Controls.Add(l3);
            pwd = new TextBox(); pwd.UseSystemPasswordChar = true; pwd.SetBounds(280, 210, 250, 28); Controls.Add(pwd);

            cbTerms = new CheckBox();
            cbTerms.Text = "我已阅读并同意《用户服务协议》";
            cbTerms.SetBounds(30, 248, 250, 24);
            Controls.Add(cbTerms);
            LinkLabel termsLink = new LinkLabel();
            termsLink.Text = "查看协议";
            termsLink.SetBounds(286, 248, 120, 24);
            termsLink.LinkClicked += delegate { try { Process.Start(baseUrl + "/legal/terms.html"); } catch { } };
            Controls.Add(termsLink);

            cbPrivacy = new CheckBox();
            cbPrivacy.Text = "我已阅读并同意《隐私政策》";
            cbPrivacy.SetBounds(30, 276, 250, 24);
            Controls.Add(cbPrivacy);
            LinkLabel privacyLink = new LinkLabel();
            privacyLink.Text = "查看隐私政策";
            privacyLink.SetBounds(286, 276, 140, 24);
            privacyLink.LinkClicked += delegate { try { Process.Start(baseUrl + "/legal/privacy.html"); } catch { } };
            Controls.Add(privacyLink);

            cbAge = new CheckBox();
            cbAge.Text = "我确认已年满 18 周岁";
            cbAge.SetBounds(30, 304, 300, 24);
            Controls.Add(cbAge);

            status = new Label();
            status.Text = "";
            status.ForeColor = Color.Firebrick;
            status.SetBounds(30, 334, 500, 40);
            Controls.Add(status);

            create = new Button();
            create.Text = "创建账号";
            create.SetBounds(280, 382, 180, 40);
            create.BackColor = Color.FromArgb(15, 118, 110);
            create.ForeColor = Color.White;
            create.FlatStyle = FlatStyle.Flat;
            create.FlatAppearance.BorderSize = 0;
            create.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            create.Click += delegate { CreateAccount(); };
            Controls.Add(create);

            Button cancel = new Button();
            cancel.Text = "取消";
            cancel.SetBounds(470, 382, 80, 40);
            cancel.Click += delegate { Close(); };
            Controls.Add(cancel);

            Label hint = new Label();
            hint.Text = "创建完成后会打开浏览器登录页，请用刚填的邮箱和密码登录；之后学生可邮箱自助注册。";
            hint.ForeColor = Color.Gray;
            hint.SetBounds(30, 440, 500, 24);
            Controls.Add(hint);
            AcceptButton = create;
        }

        void CreateAccount()
        {
            string mail = email.Text.Trim().ToLowerInvariant();
            string display = name.Text.Trim();
            string pass = pwd.Text;
            if (!mail.Contains("@") || !mail.Contains(".")) { status.Text = "请填写正确的邮箱"; email.Focus(); return; }
            if (display.Length < 2 || display.Length > 24) { status.Text = "显示名填 2–24 个字"; name.Focus(); return; }
            if (pass.Length < 6) { status.Text = "密码至少 6 位"; pwd.Focus(); return; }
            if (!cbTerms.Checked) { status.Text = "请先阅读并同意《用户服务协议》"; cbTerms.Focus(); return; }
            if (!cbPrivacy.Checked) { status.Text = "请先阅读并同意《隐私政策》"; cbPrivacy.Focus(); return; }
            if (!cbAge.Checked) { status.Text = "请确认已年满 18 周岁"; cbAge.Focus(); return; }
            create.Enabled = false;
            status.Text = "正在创建账号…";
            try
            {
                string body = "{\"role\":\"" + (role.SelectedIndex == 1 ? "pi" : "student") +
                    "\",\"email\":\"" + Esc(mail) + "\",\"name\":\"" + Esc(display) +
                    "\",\"password\":\"" + Esc(pass) +
                    "\",\"consent\":true,\"consent_version\":\"2026-12-07\"" +
                    ",\"terms\":true,\"terms_version\":\"2026-12-07\",\"age\":true}";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(baseUrl + "/api/bootstrap");
                req.Proxy = null;
                req.Method = "POST";
                req.ContentType = "application/json";
                req.Timeout = 15000;
                byte[] bytes = Encoding.UTF8.GetBytes(body);
                req.ContentLength = bytes.Length;
                using (Stream s = req.GetRequestStream()) s.Write(bytes, 0, bytes.Length);
                using (WebResponse resp = req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    sr.ReadToEnd();
                }
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (WebException ex)
            {
                string msg = ex.Message;
                try
                {
                    using (StreamReader sr = new StreamReader(ex.Response.GetResponseStream(), Encoding.UTF8))
                    {
                        char[] buf = new char[4096];
                        int n = sr.Read(buf, 0, buf.Length);
                        msg = new string(buf, 0, Math.Max(n, 0));
                    }
                    Match m = Regex.Match(msg, "\"error\"\\s*:\\s*\"((?:\\\\.|[^\"])*)\"",
                        RegexOptions.None, TimeSpan.FromMilliseconds(100));
                    if (m.Success) msg = m.Groups[1].Value.Replace("\\\"", "\"").Replace("\\\\", "\\");
                }
                catch { }
                status.Text = "创建失败：" + msg;
                create.Enabled = true;
            }
        }

        static string Esc(string s)
        {
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "").Replace("\n", "\\n");
        }
    }
}
