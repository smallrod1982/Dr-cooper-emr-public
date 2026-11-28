// AttachmentTool.cs -- the window assistants double-click instead of a terminal.
// It only starts the PowerShell scripts that sit in the same folder (in the
// 32-bit PowerShell they need), shows what they are doing, and stops them when
// the window is closed. All the real work stays in the .ps1 files.
//
// Build with build_exe.ps1 (uses the C# compiler that ships with Windows'
// .NET Framework 4, so nothing has to be installed). C# 5 syntax only.

using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace AttachmentTool
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            bool first;
            using (Mutex m = new Mutex(true, "DrCooperEmrAttachmentTool", out first))
            {
                if (!first)
                {
                    MessageBox.Show("程式已經開著了，請看工作列上的「健保附件工具」視窗。", "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MainForm());
            }
        }
    }

    // A white panel with rounded corners and a hairline border.
    class Card : Panel
    {
        public Card() { BackColor = Color.White; DoubleBuffered = true; ResizeRedraw = true; }
        static GraphicsPath Round(Rectangle r, int radius)
        {
            GraphicsPath p = new GraphicsPath(); int d = radius * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure(); return p;
        }
        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            using (GraphicsPath p = Round(new Rectangle(0, 0, Width, Height), 10)) Region = new Region(p);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath p = Round(new Rectangle(0, 0, Width - 1, Height - 1), 10))
            using (Pen pen = new Pen(Color.FromArgb(226, 232, 240))) e.Graphics.DrawPath(pen, p);
        }
    }

    // The coloured band at the top of the window.
    class HeaderPanel : Panel
    {
        public HeaderPanel() { DoubleBuffered = true; ResizeRedraw = true; }
        protected override void OnPaintBackground(PaintEventArgs e)
        {
            if (Width <= 0 || Height <= 0) return;
            using (LinearGradientBrush b = new LinearGradientBrush(ClientRectangle, Color.FromArgb(30, 58, 76), Color.FromArgb(43, 123, 185), LinearGradientMode.Horizontal))
                e.Graphics.FillRectangle(b, ClientRectangle);
        }
    }

    class MainForm : Form
    {
        const string PowerShell32 = @"C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe";
        const string PageUrl = "http://localhost:8788/";
        const string PerioUrl = "http://localhost:8789/";

        readonly string baseDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
        readonly DateTimePicker fromPicker = new DateTimePicker();
        readonly DateTimePicker toPicker = new DateTimePicker();
        readonly CheckBox practiceBox = new CheckBox();
        readonly Button startButton = new Button();
        readonly Button stopButton = new Button();
        readonly Button pageButton = new Button();
        readonly Button checkButton = new Button();
        readonly Button perioButton = new Button();
        // The perio form page runs on its own, next to (or without) a review run.
        Process perioProc;
        bool perioReady;
        readonly Label statusLabel = new Label();
        readonly Label hintLabel = new Label();
        readonly Panel statusStripe = new Panel();
        readonly TextBox logBox = new TextBox();
        Process proc;
        bool pageReady;
        bool stoppedByUser;
        string lastError = "";

        // Colours (the same family as the how-to video).
        static readonly Color Ink = Color.FromArgb(30, 41, 59);
        static readonly Color Muted = Color.FromArgb(100, 116, 139);
        static readonly Color PageBg = Color.FromArgb(241, 245, 249);
        static readonly Color Blue = Color.FromArgb(43, 123, 185);
        static readonly Color Green = Color.FromArgb(30, 152, 115);
        static readonly Color Busy = Color.FromArgb(43, 123, 185);
        static readonly Color Good = Color.FromArgb(26, 127, 55);
        static readonly Color Bad = Color.FromArgb(190, 40, 46);

        public MainForm()
        {
            Text = "健保附件工具";
            Font = new Font("Microsoft JhengHei UI", 10f);
            ClientSize = new Size(820, 660);
            MinimumSize = new Size(780, 600);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = PageBg;
            DoubleBuffered = true;

            // ---- header band ----
            HeaderPanel header = new HeaderPanel();
            header.Size = new Size(ClientSize.Width, 78); header.Dock = DockStyle.Top;    // sized first, so the right-anchored button stays in view
            Label title = new Label(); title.Text = "健保附件工具"; title.AutoSize = true; title.ForeColor = Color.White; title.BackColor = Color.Transparent;
            title.Font = new Font(Font.FontFamily, 18f, FontStyle.Bold); title.Location = new Point(22, 12);
            Label sub = new Label(); sub.Text = "Dr. Cooper EMR　·　X 光片、照片、牙周記錄表自動附件"; sub.AutoSize = true; sub.BackColor = Color.Transparent;
            sub.ForeColor = Color.FromArgb(214, 230, 242); sub.Font = new Font(Font.FontFamily, 9.5f); sub.Location = new Point(25, 48);
            checkButton.Text = "檢查這台電腦的設定"; checkButton.Size = new Size(176, 34);
            checkButton.Anchor = AnchorStyles.Top | AnchorStyles.Right; checkButton.Location = new Point(ClientSize.Width - 176 - 22, 22);
            StyleButton(checkButton, Color.White, Blue, Color.Empty);
            checkButton.Click += delegate { RunCheck(); };
            header.Controls.AddRange(new Control[] { title, sub, checkButton });

            // ---- card 1: the daily run ----
            Card runCard = new Card(); runCard.Location = new Point(20, 94); runCard.Size = new Size(780, 168);
            runCard.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Label h1 = CardTitle("每日找片、審核、上傳", Blue); h1.Location = new Point(18, 14);
            DateTime yesterday = DateTime.Today.AddDays(-1);
            Label l1 = new Label(); l1.Text = "就診日期：從"; l1.AutoSize = true; l1.ForeColor = Ink; l1.Location = new Point(18, 54);
            fromPicker.Format = DateTimePickerFormat.Custom; fromPicker.CustomFormat = "yyyy/MM/dd"; fromPicker.Width = 130; fromPicker.Location = new Point(110, 50);
            fromPicker.MaxDate = yesterday; fromPicker.Value = yesterday.AddDays(-6);
            Label l2 = new Label(); l2.Text = "到"; l2.AutoSize = true; l2.ForeColor = Ink; l2.Location = new Point(250, 54);
            toPicker.Format = DateTimePickerFormat.Custom; toPicker.CustomFormat = "yyyy/MM/dd"; toPicker.Width = 130; toPicker.Location = new Point(278, 50);
            toPicker.MaxDate = yesterday; toPicker.Value = yesterday;
            Label l3 = new Label(); l3.Text = "今天的就診要等明天再處理"; l3.AutoSize = true; l3.ForeColor = Muted; l3.Location = new Point(420, 54);
            practiceBox.Text = "練習模式：整個流程照走，但不會真的寫入 Cooper"; practiceBox.AutoSize = true; practiceBox.ForeColor = Ink; practiceBox.Location = new Point(20, 84);
            startButton.Text = "開始找片，開啟審核頁面"; startButton.Size = new Size(236, 42); startButton.Location = new Point(18, 114);
            StyleButton(startButton, Blue, Color.White, Color.Empty);
            startButton.Click += delegate { StartRun(); };
            pageButton.Text = "重新開啟審核頁面"; pageButton.Size = new Size(164, 42); pageButton.Location = new Point(264, 114); pageButton.Enabled = false;
            StyleButton(pageButton, Color.White, Blue, Blue);
            pageButton.Click += delegate { OpenPage(); };
            stopButton.Text = "停止"; stopButton.Size = new Size(92, 42); stopButton.Location = new Point(438, 114); stopButton.Enabled = false;
            StyleButton(stopButton, Color.White, Bad, Bad);
            stopButton.Click += delegate { StopRun(true); SetStatus("已停止。要再處理請按「開始」。", Muted); };
            runCard.Controls.AddRange(new Control[] { h1, l1, fromPicker, l2, toPicker, l3, practiceBox, startButton, pageButton, stopButton });

            // ---- card 2: the perio form page ----
            Card perioCard = new Card(); perioCard.Location = new Point(20, 274); perioCard.Size = new Size(780, 78);
            perioCard.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Label h2 = CardTitle("牙周病統合治療填表", Green); h2.Location = new Point(18, 12);
            Label d2 = new Label(); d2.Text = "選醫師、點病患，對照環口片填囊袋深度和牙菌斑。可以跟找片同時開。"; d2.AutoSize = false; d2.Size = new Size(560, 24); d2.ForeColor = Muted; d2.Location = new Point(20, 46);
            d2.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            perioButton.Text = "牙周病填表"; perioButton.Size = new Size(176, 42); perioButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            perioButton.Location = new Point(780 - 176 - 18, 18);
            StyleButton(perioButton, Green, Color.White, Color.Empty);
            perioButton.Click += delegate { StartPerio(); };
            perioCard.Controls.AddRange(new Control[] { h2, d2, perioButton });

            // ---- status ----
            Card statusCard = new Card(); statusCard.Location = new Point(20, 364); statusCard.Size = new Size(780, 98);
            statusCard.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            statusStripe.Location = new Point(0, 0); statusStripe.Size = new Size(6, 98); statusStripe.BackColor = Blue;
            statusLabel.Location = new Point(20, 10); statusLabel.Size = new Size(744, 30); statusLabel.Font = new Font(Font.FontFamily, 13f, FontStyle.Bold);
            statusLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            hintLabel.Location = new Point(21, 42); hintLabel.Size = new Size(744, 50); hintLabel.ForeColor = Muted;
            hintLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            statusCard.Controls.AddRange(new Control[] { statusStripe, statusLabel, hintLabel });

            // ---- messages ----
            Label logTitle = new Label(); logTitle.Text = "執行訊息"; logTitle.AutoSize = true; logTitle.ForeColor = Muted; logTitle.Font = new Font(Font.FontFamily, 9f, FontStyle.Bold);
            logTitle.Location = new Point(22, 472);
            Card logCard = new Card(); logCard.Location = new Point(20, 494); logCard.Size = new Size(780, 148);
            logCard.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            logBox.Multiline = true; logBox.ReadOnly = true; logBox.ScrollBars = ScrollBars.Vertical; logBox.WordWrap = true;
            logBox.BorderStyle = BorderStyle.None; logBox.Font = new Font("Microsoft JhengHei UI", 9f); logBox.BackColor = Color.White; logBox.ForeColor = Color.FromArgb(51, 65, 85);
            logBox.Location = new Point(12, 10); logBox.Size = new Size(756, 128);
            logBox.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            logCard.Controls.Add(logBox);

            Controls.AddRange(new Control[] { runCard, perioCard, statusCard, logTitle, logCard, header });
            // Lay the date row out from the labels' real widths (they vary with the screen's text scaling).
            fromPicker.Left = l1.Left + l1.PreferredWidth + 6;
            l2.Left = fromPicker.Right + 8;
            toPicker.Left = l2.Left + l2.PreferredWidth + 6;
            l3.Left = toPicker.Right + 12;
            SetStatus("選好日期後按「開始找片，開啟審核頁面」。", Ink);
            hintLabel.Text = "程式會找出這段日期還缺 X 光片、照片或記錄表的就診，把找到的圖列在審核頁面上讓你確認，確認後才會寫入 Cooper。";
            FormClosing += OnClosing;
            ApplyArguments(Environment.GetCommandLineArgs());
        }

        Label CardTitle(string text, Color accent)
        {
            Label l = new Label(); l.Text = text; l.AutoSize = true; l.ForeColor = Ink; l.Font = new Font(Font.FontFamily, 12f, FontStyle.Bold);
            l.Padding = new Padding(10, 0, 0, 0);
            l.Paint += delegate(object s, PaintEventArgs e) { using (SolidBrush b = new SolidBrush(accent)) e.Graphics.FillRectangle(b, 0, 3, 4, l.Height - 6); };
            return l;
        }

        // Flat buttons; a disabled one turns light grey so it does not look clickable.
        static void StyleButton(Button b, Color back, Color fore, Color border)
        {
            b.FlatStyle = FlatStyle.Flat; b.Cursor = Cursors.Hand; b.UseVisualStyleBackColor = false;
            b.Font = new Font("Microsoft JhengHei UI", 10f, FontStyle.Bold);
            b.FlatAppearance.BorderSize = border.IsEmpty ? 0 : 1;
            if (!border.IsEmpty) b.FlatAppearance.BorderColor = border;
            b.FlatAppearance.MouseOverBackColor = back == Color.White ? Color.FromArgb(239, 246, 255) : ControlPaint.Dark(back, 0.05f);
            b.FlatAppearance.MouseDownBackColor = b.FlatAppearance.MouseOverBackColor;
            EventHandler apply = delegate
            {
                if (b.Enabled) { b.BackColor = back; b.ForeColor = fore; if (!border.IsEmpty) b.FlatAppearance.BorderColor = border; }
                else { b.BackColor = Color.FromArgb(226, 232, 240); b.ForeColor = Color.FromArgb(148, 163, 184); if (!border.IsEmpty) b.FlatAppearance.BorderColor = Color.FromArgb(226, 232, 240); }
            };
            b.EnabledChanged += apply;
            apply(b, EventArgs.Empty);
        }

        // Optional, for shortcuts and testing:
        //   /from 2026-11-26 /to 2026-11-27   dates to process
        //   /practice                          tick the practice-mode box
        //   /start                             begin at once
        void ApplyArguments(string[] args)
        {
            bool start = false;
            for (int i = 1; i < args.Length; i++)
            {
                string a = args[i].ToLowerInvariant();
                DateTime d;
                if ((a == "/from" || a == "/to") && i + 1 < args.Length && DateTime.TryParse(args[i + 1], out d))
                {
                    if (d.Date > fromPicker.MaxDate) d = fromPicker.MaxDate;
                    if (a == "/from") fromPicker.Value = d.Date; else toPicker.Value = d.Date;
                    i++;
                }
                else if (a == "/practice") practiceBox.Checked = true;
                else if (a == "/start") start = true;
                else if (a == "/demo" && i + 1 < args.Length) { string state = args[i + 1].ToLowerInvariant(); i++; Shown += delegate { ShowDemo(state); }; }
            }
            if (start) Shown += delegate { StartRun(); };
        }

        // /demo ready | check : the window as it looks in that state, with made-up
        // messages and no script started -- only for the how-to video's pictures.
        void ShowDemo(string state)
        {
            fromPicker.Value = fromPicker.MaxDate.AddDays(-6); toPicker.Value = toPicker.MaxDate;
            if (state == "ready")
            {
                practiceBox.Checked = true; SetRunning(true); pageButton.Enabled = true;
                SetStatus("審核頁面已經開啟。這個視窗請保持開著。", Good);
                hintLabel.Text = "在瀏覽器的審核頁面確認圖片、按上傳。全部做完後，關掉這個視窗就結束。（練習模式：不會寫入 Cooper）";
                foreach (string l in new string[] { "=== 找 X 光片 ===", "已連線至 Dimaxis 資料庫", "已連線至 EzDent-i 資料庫（環口片備援）", "", "=== 找 90012C 口內照片 ===", "AI 辨識：這次實際送出 3 張，沿用之前的辨識紀錄 21 張", "", "=== 找記錄表照片（牙周確認單、囊袋記錄表、牙菌斑記錄表）===", "", "待確認項目：11（X 光片 4、口內照片候選 4、記錄表照片 3）", "審核頁面已就緒。逐筆確認後按「上傳已確認的項目到 Cooper」。" }) AppendLog(l);
            }
            else if (state == "check")
            {
                SetStatus("檢查完成：這台電腦可以使用。", Good);
                hintLabel.Text = "可以按「開始找片，開啟審核頁面」。";
                foreach (string l in new string[] { "[ OK ] 32-bit PowerShell：目前是 32-bit", "[ OK ] Cooper 資料夾：Y:\\COOPER", "[ OK ] 相機照片資料夾：2 個都連得到", "[ OK ] Dimaxis 資料來源（根尖片）：32-bit ODBC DSN", "[ OK ] EzDent-i 影像資料夾（環口片）", "[ OK ] EzDent-i 資料庫驅動：32-bit psqlODBC", "[ OK ] Cooper 寫入驅動（VFP OLE DB）：VFPOLEDB.1 可用", "[ OK ] AI 辨識的 API key", "[ OK ] 辨識紀錄檔的位置：共用資料夾", "[ OK ] 牙周填表資料的位置：共用資料夾", "", "這台電腦可以使用。" }) AppendLog(l);
            }
        }

        void SetStatus(string text, Color color)
        {
            statusLabel.Text = text; statusLabel.ForeColor = color == Color.Black ? Ink : color;
            statusStripe.BackColor = (color == Color.Black || color == Ink) ? Blue : color;
        }

        void AppendLog(string line)
        {
            if (logBox.TextLength > 200000) logBox.Clear();
            logBox.AppendText(line + Environment.NewLine);
        }

        bool ScriptsPresent()
        {
            if (File.Exists(Path.Combine(baseDir, "run_attachment_review.ps1")) && File.Exists(PowerShell32)) return true;
            MessageBox.Show("找不到程式檔案（run_attachment_review.ps1）。\n這個執行檔要跟其他程式檔放在同一個資料夾裡，不能單獨搬走。\n\n目前位置：" + baseDir, "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        // 牙周病填表: start perio_server.ps1 once; while it runs the button just reopens the page.
        void StartPerio()
        {
            if (perioProc != null) { if (perioReady) OpenUrl(PerioUrl); return; }
            if (!File.Exists(Path.Combine(baseDir, "perio_server.ps1")) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            perioReady = false;
            perioButton.Text = "牙周填表：啟動中…";
            AppendLog("=== 牙周病填表 ===");
            try { perioProc = Launch("perio_server.ps1", "", true); }
            catch (Exception ex) { perioProc = null; perioButton.Text = "牙周病填表"; MessageBox.Show("無法啟動牙周填表：" + ex.Message, "健保附件工具"); }
        }

        void OnPerioLine(string line)
        {
            AppendLog("[牙周] " + line);
            if (line.Contains("牙周填表頁面已就緒")) { perioReady = true; perioButton.Text = "開啟牙周填表頁面"; }
            else if (line.Contains("執行中斷：")) MessageBox.Show("牙周填表沒有啟動：\n\n" + line.Replace("執行中斷：", ""), "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        void OnPerioExited(Process p)
        {
            if (p != perioProc) return;
            try { p.Dispose(); } catch { }
            perioProc = null; perioReady = false;
            perioButton.Text = "牙周病填表";
        }

        static void KillTree(Process p)
        {
            if (p == null) return;
            try
            {
                ProcessStartInfo k = new ProcessStartInfo("taskkill.exe", "/PID " + p.Id + " /T /F");
                k.UseShellExecute = false; k.CreateNoWindow = true;
                using (Process kp = Process.Start(k)) { kp.WaitForExit(5000); }
            }
            catch { try { p.Kill(); } catch { } }
        }

        Process Launch(string script, string args)
        {
            return Launch(script, args, false);
        }

        Process Launch(string script, string args, bool perio)
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = PowerShell32;
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File \"" + Path.Combine(baseDir, script) + "\" " + args;
            psi.WorkingDirectory = baseDir;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;
            Process p = new Process();
            p.StartInfo = psi;
            p.EnableRaisingEvents = true;
            if (perio)
            {
                p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) Post(delegate { OnPerioLine(e.Data); }); };
                p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) Post(delegate { OnPerioLine(e.Data); }); };
                p.Exited += delegate { Post(delegate { OnPerioExited(p); }); };
            }
            else
            {
                p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) Post(delegate { OnLine(e.Data); }); };
                p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) Post(delegate { OnLine(e.Data); }); };
                p.Exited += delegate { Post(delegate { OnExited(p); }); };
            }
            p.Start();
            p.BeginOutputReadLine();
            p.BeginErrorReadLine();
            return p;
        }

        void Post(MethodInvoker action)
        {
            if (IsDisposed) return;
            try { BeginInvoke(action); } catch (InvalidOperationException) { }
        }

        void StartRun()
        {
            if (proc != null || !ScriptsPresent()) return;
            if (fromPicker.Value.Date > toPicker.Value.Date)
            {
                MessageBox.Show("開始日期不能晚於結束日期。", "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            logBox.Clear(); pageReady = false; stoppedByUser = false; lastError = "";
            string args = "-StartDate " + fromPicker.Value.ToString("yyyy-MM-dd") + " -EndDate " + toPicker.Value.ToString("yyyy-MM-dd");
            if (practiceBox.Checked) args += " -SimulateUpload";
            SetRunning(true);
            SetStatus("準備中…", Color.FromArgb(37, 99, 235));
            hintLabel.Text = "第一次處理比較久（要連資料庫、辨識照片），請稍候。期間如果跳出要輸入密碼或 API key 的視窗，請照著輸入。";
            try { proc = Launch("run_attachment_review.ps1", args); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        void RunCheck()
        {
            if (proc != null || !ScriptsPresent()) return;
            logBox.Clear(); pageReady = false; stoppedByUser = false; lastError = "";
            SetRunning(true);
            SetStatus("正在檢查這台電腦的設定…", Color.FromArgb(37, 99, 235));
            hintLabel.Text = "逐項檢查能不能連到 Cooper、X 光資料庫、相機資料夾等等，只檢查、不會改任何東西。結果在下面。";
            try { proc = Launch("check_setup.ps1", "-TextOnly"); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        void SetRunning(bool running)
        {
            startButton.Enabled = !running; checkButton.Enabled = !running; stopButton.Enabled = running;
            fromPicker.Enabled = !running; toPicker.Enabled = !running; practiceBox.Enabled = !running;
            if (!running) pageButton.Enabled = false;
        }

        void OnLine(string line)
        {
            AppendLog(line);
            Color busy = Color.FromArgb(37, 99, 235);
            if (line.Contains("=== 找 X 光片")) SetStatus("正在找 X 光片…", busy);
            else if (line.Contains("=== 找 90012C")) SetStatus("正在找口內照片…", busy);
            else if (line.Contains("=== 找記錄表")) SetStatus("正在找記錄表照片…", busy);
            else if (line.Contains("還沒辨識過")) SetStatus("正在用 AI 辨識新照片，請稍候…", busy);
            else if (line.Contains("待確認項目")) SetStatus("正在產生審核頁面…", busy);
            else if (line.Contains("自動上傳：")) SetStatus("正在自動上傳…", busy);
            else if (line.Contains("審核頁面已就緒"))
            {
                pageReady = true; pageButton.Enabled = true;
                SetStatus("審核頁面已經開啟。這個視窗請保持開著。", Color.FromArgb(26, 127, 55));
                hintLabel.Text = "在瀏覽器的審核頁面確認圖片、按上傳。全部做完後，關掉這個視窗就結束。"
                    + (practiceBox.Checked ? "（練習模式：不會寫入 Cooper）" : "");
                Activate();
            }
            else if (line.Contains("執行中斷：") || line.Contains("請用 32-bit PowerShell")) lastError = line.Replace("執行中斷：", "");
            else if (line.Contains("有 ") && line.Contains("項還沒準備好")) lastError = line;
        }

        void OnExited(Process p)
        {
            if (p != proc) return;
            bool wasCheck = p.StartInfo.Arguments.Contains("check_setup.ps1");
            try { p.Dispose(); } catch { }
            proc = null;
            SetRunning(false);
            if (stoppedByUser) return;
            if (wasCheck)
            {
                if (lastError.Length > 0) { SetStatus("檢查完成：" + lastError.Trim(), Color.Firebrick); hintLabel.Text = "下面標「缺少」的項目，照箭頭後面的說明處理，或把這個畫面拍給管理的人。"; }
                else { SetStatus("檢查完成：這台電腦可以使用。", Color.FromArgb(26, 127, 55)); hintLabel.Text = "可以按「開始找片，開啟審核頁面」。"; }
            }
            else if (lastError.Length > 0) { SetStatus("沒有完成：" + lastError.Trim(), Color.Firebrick); hintLabel.Text = "可以先按「檢查這台電腦的設定」看是哪裡有問題；不知道怎麼處理時，把這個畫面拍給管理的人。"; }
            else if (pageReady) { SetStatus("已結束。", Color.DimGray); hintLabel.Text = "要再處理請按「開始」。"; }
            else { SetStatus("程式意外結束，請看下面最後幾行訊息。", Color.Firebrick); hintLabel.Text = "把這個畫面拍給管理的人。"; }
        }

        void OpenPage() { OpenUrl(PageUrl); }

        void OpenUrl(string url)
        {
            try { Process.Start(url); } catch (Exception ex) { MessageBox.Show("打不開瀏覽器：" + ex.Message, "健保附件工具"); }
        }

        // The scripts start helpers of their own (ffmpeg), so the whole tree has to go.
        void StopRun(bool byUser)
        {
            if (proc == null) return;
            stoppedByUser = byUser;
            try
            {
                ProcessStartInfo k = new ProcessStartInfo("taskkill.exe", "/PID " + proc.Id + " /T /F");
                k.UseShellExecute = false; k.CreateNoWindow = true;
                using (Process kp = Process.Start(k)) { kp.WaitForExit(5000); }
            }
            catch { try { proc.Kill(); } catch { } }
            proc = null;
            SetRunning(false);
        }

        void OnClosing(object sender, FormClosingEventArgs e)
        {
            if ((proc != null && pageReady) || perioProc != null)
            {
                string what = (proc != null && pageReady ? "審核頁面就不能再上傳或撤回了" : "")
                    + (proc != null && pageReady && perioProc != null ? "，" : "")
                    + (perioProc != null ? "牙周填表頁面就不能再儲存了（已經儲存的不會不見）" : "");
                DialogResult r = MessageBox.Show("關掉後" + what + "。\n\n確定都做完了嗎？", "健保附件工具", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                if (r != DialogResult.Yes) { e.Cancel = true; return; }
            }
            StopRun(true);
            KillTree(perioProc); perioProc = null;
        }
    }
}
