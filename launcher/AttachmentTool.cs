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
        readonly Button aiButton = new Button();
        Process aiProc;
        readonly Button siteButton = new Button();
        readonly Button updateButton = new Button();
        bool restartAfterUpdate;
        string updateNote = "";
        // A newer version found by the check made on start (StartUpdateCheck): its date, or "".
        string updateAvailable = "";
        bool updatePrompted, updatePromptPending;    // 「已經是最新版」 or 「已取消」 from update_program.ps1
        Process siteProc;
        // 「逐日寫入上傳清單」 (make_list.ps1): Cooper's upload list for the days that have none, one per day.
        readonly Button listButton = new Button();
        Process listProc;
        readonly Button perioButton = new Button();
        readonly Button installButton = new Button();
        bool autoFixable;
        // The perio form page runs on its own, next to (or without) a review run.
        Process perioProc;
        bool perioReady;
        // 「X 光 finding 還沒填」 (xray_finding_check.ps1): read-only list, its own dates.
        readonly Button findingButton = new Button();
        readonly DateTimePicker findFrom = new DateTimePicker();
        readonly DateTimePicker findTo = new DateTimePicker();
        Process findingProc;
        // 「填寫 finding」 (finding_server.ps1): films on the left, the template to fill in on the right.
        readonly Button fillButton = new Button();
        Process fillProc;
        bool fillReady;
        const string FillUrl = "http://localhost:8790/";
        // 「檢查抽審資料」 (sampling_server.ps1): the cases 健保署 drew, films and chart side by side; look only.
        // 「病歷更動清單」 is a page of the same server: whose chart was changed, for the assistant.
        readonly Button sampleButton = new Button();
        readonly Button changesButton = new Button();
        // 「重新產生上傳清單」 (make_list.ps1 -Remake): the days whose list is older than the chart.
        readonly Button remakeButton = new Button();
        Process sampleProc;
        // Upload lists made before the chart was written (stale_list_check.ps1): counted on start and every half hour.
        Process staleProc;
        int staleCount;
        string staleMonths = "";    // one line per visit month, with the date its claim is due
        bool stalePrompted, stalePromptPending, promptOpen;
        readonly System.Windows.Forms.Timer staleTimer = new System.Windows.Forms.Timer();
        bool sampleReady;
        const string SampleUrl = "http://localhost:8791/";
        readonly Label statusLabel = new Label();
        readonly Label hintLabel = new Label();
        readonly Panel statusStripe = new Panel();
        // Coloured lines (problems red, reminders amber, OK green), so the important ones stand out.
        readonly RichTextBox logBox = new RichTextBox();
        readonly Font logBold = new Font("Microsoft JhengHei UI", 9.5f, FontStyle.Bold);
        // 練習模式 / 正式模式, always in view next to the buttons.
        readonly Label modeLabel = new Label();
        // Moves while a script is working and nothing is asked of the person yet.
        readonly ProgressBar busyBar = new ProgressBar();
        readonly Card statusCard = new Card();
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
            // The exe's own icon (launcher\app.ico) on the title bar and taskbar too.
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            try { File.Delete(Application.ExecutablePath + ".old"); } catch { }    // left by 「更新程式」 when it replaced this running file
            Font = new Font("Microsoft JhengHei UI", 10f);
            ClientSize = new Size(900, 744);
            MinimumSize = new Size(920, 684);    // room for the four header buttons beside the subtitle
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
            // 「AI 設定」: ai_settings.ps1's window (use AI or not, service, key, model, test).
            aiButton.Text = "AI 設定"; aiButton.Size = new Size(84, 34);
            aiButton.Anchor = AnchorStyles.Top | AnchorStyles.Right; aiButton.Location = new Point(checkButton.Left - 84 - 8, 22);
            StyleButton(aiButton, Color.White, Blue, Color.Empty);
            aiButton.Click += delegate { OpenAiSettings(); };
            // 「位置設定」: site_settings.ps1's window (Cooper folder, periapical and pano databases, camera folders).
            siteButton.Text = "位置設定"; siteButton.Size = new Size(92, 34);
            siteButton.Anchor = AnchorStyles.Top | AnchorStyles.Right; siteButton.Location = new Point(aiButton.Left - 92 - 8, 22);
            StyleButton(siteButton, Color.White, Blue, Color.Empty);
            siteButton.Click += delegate { OpenSiteSettings(); };
            // 「更新程式」: update_program.ps1 (newest version from the public repo; this PC's settings and data stay).
            updateButton.Text = "更新程式"; updateButton.Size = new Size(92, 34);
            updateButton.Anchor = AnchorStyles.Top | AnchorStyles.Right; updateButton.Location = new Point(siteButton.Left - 92 - 8, 22);
            StyleButton(updateButton, Color.White, Blue, Color.Empty);
            updateButton.Click += delegate { RunUpdate(); };
            header.Controls.AddRange(new Control[] { title, sub, updateButton, siteButton, aiButton, checkButton });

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
            listButton.Text = "逐日寫入上傳清單"; listButton.Size = new Size(164, 34); listButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            listButton.Location = new Point(780 - 164 - 18, 12);
            StyleButton(listButton, Color.White, Blue, Blue);
            listButton.Click += delegate { OpenMakeList(false); };
            practiceBox.Text = "練習模式：整個流程照走，但不會真的寫入 Cooper"; practiceBox.AutoSize = true; practiceBox.ForeColor = Ink; practiceBox.Location = new Point(20, 84);
            startButton.Text = "開始找片，開啟審核頁面"; startButton.Size = new Size(236, 42); startButton.Location = new Point(18, 114);
            StyleButton(startButton, Blue, Color.White, Color.Empty);
            startButton.Click += delegate { StartRun(); };
            pageButton.Text = "重新開啟審核頁面"; pageButton.Size = new Size(164, 42); pageButton.Location = new Point(264, 114); pageButton.Enabled = false;
            StyleButton(pageButton, Color.White, Blue, Blue);
            // While a run is on: reopen its page. Between runs: pick up the last run's review.
            pageButton.Click += delegate { if (proc == null) StartResume(); else OpenPage(); };
            stopButton.Text = "停止"; stopButton.Size = new Size(92, 42); stopButton.Location = new Point(438, 114); stopButton.Enabled = false;
            StyleButton(stopButton, Color.White, Bad, Bad);
            stopButton.Click += delegate { StopRun(true); SetStatus("已停止。要再處理請按「開始」。", Muted); };
            modeLabel.Size = new Size(214, 42); modeLabel.Location = new Point(780 - 214 - 18, 114); modeLabel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            modeLabel.TextAlign = ContentAlignment.MiddleCenter; modeLabel.Font = new Font("Microsoft JhengHei UI", 9.5f, FontStyle.Bold);
            practiceBox.CheckedChanged += delegate { RefreshMode(); };
            runCard.Controls.AddRange(new Control[] { h1, l1, fromPicker, l2, toPicker, l3, practiceBox, startButton, pageButton, stopButton, modeLabel, listButton });
            RefreshMode();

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

            // ---- card 3: X-ray lines whose finding is still the bare template ----
            Card findCard = new Card(); findCard.Location = new Point(20, 364); findCard.Size = new Size(780, 78);
            findCard.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Label h3 = CardTitle("X 光 finding 還沒填", Color.FromArgb(124, 58, 237)); h3.Location = new Point(18, 12);
            Label f1 = new Label(); f1.Text = "就診日期：從"; f1.AutoSize = true; f1.ForeColor = Ink; f1.Location = new Point(20, 48);
            findFrom.Format = DateTimePickerFormat.Custom; findFrom.CustomFormat = "yyyy/MM/dd"; findFrom.Width = 130; findFrom.Location = new Point(110, 44);
            findFrom.MaxDate = DateTime.Today; findFrom.Value = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1).AddMonths(-1);    // the whole of last month and this month so far
            Label f2 = new Label(); f2.Text = "到"; f2.AutoSize = true; f2.ForeColor = Ink; f2.Location = new Point(250, 48);
            findTo.Format = DateTimePickerFormat.Custom; findTo.CustomFormat = "yyyy/MM/dd"; findTo.Width = 130; findTo.Location = new Point(278, 44);
            findTo.MaxDate = DateTime.Today; findTo.Value = DateTime.Today;
            findingButton.Text = "列出還沒填的"; findingButton.Size = new Size(140, 33); findingButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            findingButton.Location = new Point(780 - 140 - 18, 8);    // three buttons: above the date row, not beside it
            StyleButton(findingButton, Color.White, Color.FromArgb(124, 58, 237), Color.FromArgb(124, 58, 237));
            findingButton.Click += delegate { StartFindingCheck(); };
            fillButton.Text = "填寫 finding"; fillButton.Size = new Size(140, 33); fillButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            fillButton.Location = new Point(findingButton.Left - 140 - 8, 8);
            StyleButton(fillButton, Color.FromArgb(124, 58, 237), Color.White, Color.Empty);
            fillButton.Click += delegate { StartFill(); };
            sampleButton.Text = "檢查抽審資料"; sampleButton.Size = new Size(140, 33); sampleButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            sampleButton.Location = new Point(fillButton.Left - 140 - 8, 8);
            StyleButton(sampleButton, Color.FromArgb(124, 58, 237), Color.White, Color.Empty);
            sampleButton.Click += delegate { StartSample(""); };
            changesButton.Text = "病歷更動清單"; changesButton.Size = new Size(140, 28); changesButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            changesButton.Location = new Point(findingButton.Left, 45);
            StyleButton(changesButton, Color.White, Color.FromArgb(124, 58, 237), Color.FromArgb(124, 58, 237));
            changesButton.Click += delegate { StartSample("changes"); };
            remakeButton.Text = "重新產生上傳清單"; remakeButton.Size = new Size(168, 28); remakeButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            remakeButton.Location = new Point(changesButton.Left - 168 - 8, 45);
            StyleButton(remakeButton, Color.White, Color.FromArgb(124, 58, 237), Color.FromArgb(124, 58, 237));
            remakeButton.Click += delegate { OpenMakeList(true); };
            findCard.Controls.AddRange(new Control[] { h3, f1, findFrom, f2, findTo, sampleButton, fillButton, findingButton, remakeButton, changesButton });

            // ---- status ----
            statusCard.Location = new Point(20, 454); statusCard.Size = new Size(780, 98);
            busyBar.Style = ProgressBarStyle.Marquee; busyBar.MarqueeAnimationSpeed = 28; busyBar.Location = new Point(6, 88); busyBar.Size = new Size(774, 10);
            busyBar.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom; busyBar.Visible = false;
            statusCard.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            statusStripe.Location = new Point(0, 0); statusStripe.Size = new Size(6, 98); statusStripe.BackColor = Blue;
            statusLabel.Location = new Point(20, 10); statusLabel.Size = new Size(744, 30); statusLabel.Font = new Font(Font.FontFamily, 13f, FontStyle.Bold);
            statusLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            hintLabel.Location = new Point(21, 42); hintLabel.Size = new Size(744, 44); hintLabel.ForeColor = Muted;
            hintLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            installButton.Text = "自動安裝缺少的元件"; installButton.Size = new Size(190, 40); installButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            installButton.Location = new Point(780 - 190 - 16, 12); installButton.Visible = false;
            StyleButton(installButton, Color.FromArgb(217, 119, 6), Color.White, Color.Empty);
            installButton.Click += delegate { RunInstall(); };
            statusCard.Controls.AddRange(new Control[] { statusStripe, installButton, statusLabel, hintLabel, busyBar });

            // ---- messages ----
            Label logTitle = new Label(); logTitle.Text = "執行訊息"; logTitle.AutoSize = true; logTitle.ForeColor = Muted; logTitle.Font = new Font(Font.FontFamily, 9f, FontStyle.Bold);
            logTitle.Location = new Point(22, 562);
            Card logCard = new Card(); logCard.Location = new Point(20, 584); logCard.Size = new Size(780, 142);
            logCard.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            logBox.Multiline = true; logBox.ReadOnly = true; logBox.ScrollBars = RichTextBoxScrollBars.Vertical; logBox.WordWrap = true; logBox.DetectUrls = false; logBox.TabStop = false;
            logBox.BorderStyle = BorderStyle.None; logBox.Font = new Font("Microsoft JhengHei UI", 9.5f); logBox.BackColor = Color.White; logBox.ForeColor = Color.FromArgb(51, 65, 85);
            logBox.Location = new Point(12, 10); logBox.Size = new Size(756, 122);
            logBox.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            logCard.Controls.Add(logBox);

            Controls.AddRange(new Control[] { runCard, perioCard, findCard, statusCard, logTitle, logCard, header });
            // Lay the date row out from the labels' real widths (they vary with the screen's text scaling).
            fromPicker.Left = l1.Left + l1.PreferredWidth + 6;
            l2.Left = fromPicker.Right + 8;
            toPicker.Left = l2.Left + l2.PreferredWidth + 6;
            l3.Left = toPicker.Right + 12;
            findFrom.Left = f1.Left + f1.PreferredWidth + 6;
            f2.Left = findFrom.Right + 8;
            findTo.Left = f2.Left + f2.PreferredWidth + 6;
            SetStatus("選好日期後按「開始找片，開啟審核頁面」。", Ink);
            hintLabel.Text = "程式會找出這段日期還缺 X 光片、照片或記錄表的就診，把找到的圖列在審核頁面上讓你確認，確認後才會寫入 Cooper。";
            RefreshPageButton(false);
            FormClosing += OnClosing;
            ApplyArguments(Environment.GetCommandLineArgs());
            // Check this PC on every start (a few seconds), unless told to do something else.
            Shown += delegate { if (proc == null && !skipAutoCheck) RunCheck(); if (!skipAutoCheck) { StartUpdateCheck(); StartStaleCheck(); staleTimer.Interval = 30 * 60 * 1000; staleTimer.Tick += delegate { StartStaleCheck(); }; staleTimer.Start(); } };
        }
        bool skipAutoCheck;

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
                else if (a == "/demo" && i + 1 < args.Length) { string state = args[i + 1].ToLowerInvariant(); i++; skipAutoCheck = true; Shown += delegate { ShowDemo(state); }; }
                else if (a == "/nocheck") skipAutoCheck = true;
            }
            if (start) { skipAutoCheck = true; Shown += delegate { StartRun(); }; }
        }

        // /demo ready | check : the window as it looks in that state, with made-up
        // messages and no script started -- only for the how-to video's pictures.
        void ShowDemo(string state)
        {
            fromPicker.Value = fromPicker.MaxDate.AddDays(-6); toPicker.Value = toPicker.MaxDate;
            if (state == "ready")
            {
                practiceBox.Checked = true; SetRunning(true); pageButton.Enabled = true; busyBar.Visible = false;
                SetStatus("審核頁面已經開啟。這個視窗請保持開著。", Good);
                hintLabel.Text = "在瀏覽器的審核頁面確認圖片、按上傳。全部做完後，關掉這個視窗就結束。【練習模式：不會寫入 Cooper】";
                foreach (string l in new string[] { "=== 找 X 光片 ===", "已連線至 Dimaxis 資料庫", "已連線至 EzDent-i 資料庫（環口片備援）", "", "=== 找 90012C 口內照片 ===", "AI 辨識：這次實際送出 3 張，沿用之前的辨識紀錄 21 張", "", "=== 找記錄表照片（牙周確認單、囊袋記錄表、牙菌斑記錄表）===", "", "待確認項目：11（X 光片 4、口內照片候選 4、記錄表照片 3）", "審核頁面已就緒。逐筆確認後按「上傳已確認的項目到 Cooper」。" }) AppendLog(l);
            }
            else if (state == "check")
            {
                SetStatus("檢查完成：這台電腦可以使用。", Good);
                hintLabel.Text = "可以按「開始找片，開啟審核頁面」。";
                foreach (string l in new string[] { "[ OK ] 32-bit PowerShell：目前是 32-bit", "[ OK ] Cooper 資料夾：Y:\\COOPER", "[ OK ] 相機照片資料夾：2 個都連得到", "[ OK ] Dimaxis 資料來源（根尖片）：32-bit ODBC DSN", "[ OK ] EzDent-i 影像資料夾（環口片）", "[ OK ] EzDent-i 資料庫驅動：32-bit psqlODBC", "[ OK ] Cooper 寫入驅動（VFP OLE DB）：VFPOLEDB.1 可用", "[ OK ] AI 辨識的 API key", "[ OK ] 辨識紀錄檔的位置：共用資料夾", "[ OK ] 牙周填表資料的位置：共用資料夾", "", "這台電腦可以使用。" }) AppendLog(l);
            }
        }

        // The status card says how things stand at a glance: a mark in front of
        // the text and a tint behind it (green = fine, red = needs attention,
        // blue = working).
        void SetStatus(string text, Color color)
        {
            int c = color.ToArgb();
            bool good = c == Good.ToArgb(), bad = c == Color.Firebrick.ToArgb() || c == Bad.ToArgb();
            bool busy = c == Color.FromArgb(37, 99, 235).ToArgb() || c == Color.FromArgb(217, 119, 6).ToArgb();
            statusLabel.Text = (good ? "✓ " : bad ? "⚠ " : "") + text; statusLabel.ForeColor = color == Color.Black ? Ink : color;
            statusStripe.BackColor = (color == Color.Black || color == Ink) ? Blue : color;
            statusCard.BackColor = good ? Color.FromArgb(240, 250, 243) : bad ? Color.FromArgb(254, 242, 242) : busy ? Color.FromArgb(239, 246, 255) : Color.White;
            statusCard.Invalidate();
        }

        void RefreshMode()
        {
            bool p = practiceBox.Checked;
            modeLabel.Text = p ? "練習模式\n不會寫入 Cooper" : "正式模式\n上傳會寫入 Cooper";
            modeLabel.BackColor = p ? Color.FromArgb(255, 243, 214) : Color.FromArgb(232, 240, 254);
            modeLabel.ForeColor = p ? Color.FromArgb(154, 103, 0) : Blue;
            startButton.Text = p ? "開始找片（練習模式）" : "開始找片，開啟審核頁面";
        }

        void AppendLog(string line)
        {
            if (logBox.TextLength > 200000) logBox.Clear();
            Color c = Color.FromArgb(51, 65, 85); bool bold = false;
            if (line.Contains("[缺少]") || line.Contains("執行中斷") || line.Contains("還沒準備好")) { c = Bad; bold = true; }
            else if (line.Contains("[提醒]") || line.Contains("[選用]") || line.Contains("警告") || line.TrimStart().StartsWith("→")) c = Color.FromArgb(180, 83, 9);
            else if (line.Contains("審核頁面已就緒") || line.Contains("這台電腦可以使用")) { c = Good; bold = true; }
            else if (line.Contains("[ OK ]")) c = Good;
            else if (line.StartsWith("===")) { c = Blue; bold = true; }
            logBox.SelectionStart = logBox.TextLength; logBox.SelectionLength = 0;
            logBox.SelectionColor = c; logBox.SelectionFont = bold ? logBold : logBox.Font;
            logBox.AppendText(line + Environment.NewLine);
            logBox.ScrollToCaret();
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

        // X 光 finding 還沒填: xray_finding_check.ps1 reads Cooper (read-only), writes the list and opens it.
        void StartFindingCheck()
        {
            if (findingProc != null) return;
            if (!File.Exists(Path.Combine(baseDir, "xray_finding_check.ps1")) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            if (findFrom.Value.Date > findTo.Value.Date) { MessageBox.Show("開始日期不能晚於結束日期。", "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            findingButton.Enabled = false; findingButton.Text = "讀取病歷中…";
            AppendLog("=== X 光 finding 還沒填 ===");
            string args = "-StartDate " + findFrom.Value.ToString("yyyy-MM-dd") + " -EndDate " + findTo.Value.ToString("yyyy-MM-dd");
            try { findingProc = LaunchSide("xray_finding_check.ps1", args, OnFindingLine, OnFindingExited); }
            catch (Exception ex) { findingProc = null; findingButton.Enabled = true; findingButton.Text = "列出還沒填的"; MessageBox.Show("無法啟動：" + ex.Message, "健保附件工具"); }
        }

        void OnFindingLine(string line)
        {
            if (line.StartsWith("##progress")) return;
            AppendLog("[finding] " + line);
            if (line.Contains("執行中斷：")) MessageBox.Show("沒有列出來：\n\n" + line.Replace("執行中斷：", ""), "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        void OnFindingExited(Process p)
        {
            if (p != findingProc) return;
            try { p.Dispose(); } catch { }
            findingProc = null;
            findingButton.Enabled = true; findingButton.Text = "列出還沒填的";
        }

        // 填寫 finding: start finding_server.ps1 once; while it runs the button just reopens the page.
        void StartFill()
        {
            if (fillProc != null) { if (fillReady) OpenUrl(FillUrl); return; }
            if (!File.Exists(Path.Combine(baseDir, "finding_server.ps1")) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            fillReady = false;
            fillButton.Text = "啟動中…";
            AppendLog("=== 填寫 X 光 finding ===");
            try { fillProc = LaunchSide("finding_server.ps1", "", OnFillLine, OnFillExited); }
            catch (Exception ex) { fillProc = null; fillButton.Text = "填寫 finding"; MessageBox.Show("無法啟動：" + ex.Message, "健保附件工具"); }
        }

        void OnFillLine(string line)
        {
            AppendLog("[finding] " + line);
            if (line.Contains("finding 填寫頁面已就緒")) { fillReady = true; fillButton.Text = "開啟填寫頁面"; }
            else if (line.Contains("執行中斷：")) MessageBox.Show("填寫頁面沒有啟動：\n\n" + line.Replace("執行中斷：", ""), "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        void OnFillExited(Process p)
        {
            if (p != fillProc) return;
            try { p.Dispose(); } catch { }
            fillProc = null; fillReady = false;
            fillButton.Text = "填寫 finding";
        }

        // 檢查抽審資料: like 填寫 finding, started once, then the button reopens the page.
        void StartSample(string page)
        {
            if (sampleProc != null) { if (sampleReady) OpenUrl(SampleUrl + page); return; }
            if (!File.Exists(Path.Combine(baseDir, "sampling_server.ps1")) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            sampleReady = false;
            sampleButton.Text = "啟動中…";
            AppendLog("=== 檢查抽審資料 ===");
            try { sampleProc = LaunchSide("sampling_server.ps1", page == "" ? "" : "-Page " + page, OnSampleLine, OnSampleExited); }
            catch (Exception ex) { sampleProc = null; sampleButton.Text = "檢查抽審資料"; MessageBox.Show("無法啟動：" + ex.Message, "健保附件工具"); }
        }

        void OnSampleLine(string line)
        {
            if (line.StartsWith("##stale")) { OnStaleLine(line); return; }
            AppendLog("[抽審] " + line);
            if (line.Contains("抽審檢視頁面已就緒")) { sampleReady = true; sampleButton.Text = "開啟抽審頁面"; }
            else if (line.Contains("執行中斷：")) MessageBox.Show("抽審頁面沒有啟動：\n\n" + line.Replace("執行中斷：", ""), "健保附件工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        void OnSampleExited(Process p)
        {
            if (p != sampleProc) return;
            try { p.Dispose(); } catch { }
            sampleProc = null; sampleReady = false;
            sampleButton.Text = "檢查抽審資料";
        }

        // 2026-12-28, the clinic: 「可否自動檢查提醒助理需要重新產生上傳清單」. Reads Cooper only.
        void StartStaleCheck()
        {
            if (staleProc != null || !File.Exists(Path.Combine(baseDir, "stale_list_check.ps1")) || !File.Exists(PowerShell32)) return;
            try { staleProc = LaunchSide("stale_list_check.ps1", "", OnStaleLine, delegate(Process p) { try { p.Dispose(); } catch { } staleProc = null; }); }
            catch { staleProc = null; }
        }
        void OnStaleLine(string line)
        {
            int n;
            if (line.StartsWith("##stalemonths")) { staleMonths = StaleMonthText(line.Substring(13)); return; }
            if (!line.StartsWith("##stale ")) { AppendLog("[上傳清單] " + line); return; }
            if (!int.TryParse(line.Substring(8).Trim(), out n)) return;
            staleCount = n;
            changesButton.Text = n > 0 ? "要重新產生 " + n : "病歷更動清單";
            StyleButton(changesButton, n > 0 ? Color.FromArgb(185, 28, 28) : Color.White, n > 0 ? Color.White : Color.FromArgb(124, 58, 237), n > 0 ? Color.Empty : Color.FromArgb(124, 58, 237));
            tips.SetToolTip(changesButton, n > 0 ? "病歷更動清單：先產生上傳清單、之後才補寫病歷的有 " + n + " 次就診，要重新產生上傳清單" : "");
            MaybePromptStale();
        }
        // "202612=22/8" -> 12 月：22 次就診（8 天），1/20 前要做完. The clinic's assistant (2026-12-28): last month's
        // claim is sent before the 20th, and the charts can be changed until then.
        static string StaleMonthText(string s)
        {
            StringBuilder b = new StringBuilder();
            foreach (System.Text.RegularExpressions.Match m in System.Text.RegularExpressions.Regex.Matches(s, @"(\d{4})(\d\d)=(\d+)/(\d+)"))
            {
                int month = int.Parse(m.Groups[2].Value); DateTime due = new DateTime(int.Parse(m.Groups[1].Value), month, 20).AddMonths(1);
                b.Append("・" + month + " 月：" + m.Groups[3].Value + " 次就診（" + m.Groups[4].Value + " 天），" + (DateTime.Today > due ? "申報期限 " + due.Month + "/20 已過，加簽送出前請先跟助理確認" : due.Month + "/20 申報前要做完") + "\n");
            }
            return b.ToString();
        }
        // Asked once a day on each PC, and not while something else is running or being asked.
        void MaybePromptStale()
        {
            if (staleCount == 0 || stalePrompted) return;
            if (proc != null || promptOpen) { stalePromptPending = true; return; }
            string mark = Path.Combine(baseDir, "finding_reports\\stale_reminded.txt"), today = DateTime.Today.ToString("yyyyMMdd");
            stalePrompted = true;
            try { if (File.Exists(mark) && File.ReadAllText(mark).Trim() == today) return; Directory.CreateDirectory(Path.GetDirectoryName(mark)); File.WriteAllText(mark, today); } catch { }
            promptOpen = true;
            DialogResult a = MessageBox.Show(this, "有 " + staleCount + " 次就診，要重新產生上傳清單。\n" + staleMonths + "\n原因：上傳清單先產生了，醫師之後才補寫 finding 或修改病歷。病歷內容是新的，但上傳清單裡的病歷還是舊的。\n\n沒有重新產生就加簽送出，送出去的會是舊病歷。\n\n要現在打開「病歷更動清單」，看是哪些患者、改了什麼嗎？\n（重新產生：按主視窗的「重新產生上傳清單」）", "健保附件工具", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            promptOpen = false;
            if (a == DialogResult.Yes) StartSample("changes");
            if (updatePromptPending) { updatePromptPending = false; MaybePromptUpdate(); }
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
            psi.EnvironmentVariables["DRCOOPER_PROGRESS"] = "1";    // the scripts then print "##progress <step> <done> <total> <text>" lines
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

        // A script beside the main run, with its own line and exit handlers.
        Process LaunchSide(string script, string args, Action<string> onLine, Action<Process> onExit)
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = PowerShell32;
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File \"" + Path.Combine(baseDir, script) + "\" " + args;
            psi.WorkingDirectory = baseDir;
            psi.UseShellExecute = false; psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true; psi.RedirectStandardError = true;
            psi.StandardOutputEncoding = Encoding.UTF8; psi.StandardErrorEncoding = Encoding.UTF8;
            Process p = new Process();
            p.StartInfo = psi;
            p.EnableRaisingEvents = true;
            p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) Post(delegate { onLine(e.Data); }); };
            p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) Post(delegate { onLine(e.Data); }); };
            p.Exited += delegate { Post(delegate { onExit(p); }); };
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
            hintLabel.Text = "第一次處理比較久（要連資料庫、辨識照片），請稍候。期間如果跳出要輸入資料庫密碼的視窗，請照著輸入。";
            try { proc = Launch("run_attachment_review.ps1", args); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        void RunCheck()
        {
            if (proc != null || !ScriptsPresent()) return;
            logBox.Clear(); pageReady = false; stoppedByUser = false; lastError = ""; autoFixable = false; noAi = false;
            installButton.Visible = false; statusLabel.Width = 744; hintLabel.Width = 744;
            SetRunning(true);
            SetStatus("正在檢查這台電腦的設定…", Color.FromArgb(37, 99, 235));
            hintLabel.Text = "逐項檢查能不能連到 Cooper、X 光資料庫、相機資料夾等等，只檢查、不會改任何東西。結果在下面。";
            try { proc = Launch("check_setup.ps1", "-TextOnly"); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        // Downloads/installs what the check marked as fixable; asks first in a dialog of its own.
        void RunInstall()
        {
            if (proc != null || !File.Exists(Path.Combine(baseDir, "install_prereqs.ps1"))) return;
            logBox.Clear(); stoppedByUser = false; lastError = "";
            installButton.Visible = false; statusLabel.Width = 744; hintLabel.Width = 744;
            SetRunning(true);
            SetStatus("正在自動安裝缺少的元件…", Color.FromArgb(217, 119, 6));
            hintLabel.Text = "會先跳出視窗列出要做的事；需要系統管理員權限時 Windows 會再問一次。下載可能要幾分鐘。";
            try { proc = Launch("install_prereqs.ps1", ""); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        // Replaces the program files with the newest public version (update_program.ps1 asks first).
        // On every start (2026-12-02, asked by the clinic): is there a newer version?
        // Runs on its own, next to the PC check; says nothing when offline or up to date.
        void StartUpdateCheck()
        {
            string script = Path.Combine(baseDir, "update_program.ps1");
            if (!File.Exists(script) || !File.Exists(PowerShell32) || Directory.Exists(Path.Combine(baseDir, ".git"))) return;
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(PowerShell32, "-NoProfile -ExecutionPolicy Bypass -File \"" + script + "\" -CheckOnly");
                psi.WorkingDirectory = baseDir; psi.UseShellExecute = false; psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true; psi.RedirectStandardError = true; psi.StandardOutputEncoding = Encoding.UTF8;
                Process cp = new Process(); cp.StartInfo = psi; cp.EnableRaisingEvents = true;
                cp.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                {
                    if (e.Data != null && e.Data.StartsWith("##update-available ")) { string when = e.Data.Substring(19).Trim(); Post(delegate { OnUpdateAvailable(when); }); }
                };
                cp.Exited += delegate { try { cp.Dispose(); } catch { } };
                cp.Start(); cp.BeginOutputReadLine(); cp.BeginErrorReadLine();
            }
            catch { }
        }
        void OnUpdateAvailable(string when)
        {
            updateAvailable = when.Length > 0 ? when : "?";
            updateButton.Text = "有新版本"; StyleButton(updateButton, Color.FromArgb(217, 119, 6), Color.White, Color.Empty);
            tips.SetToolTip(updateButton, "有 " + updateAvailable + " 的新版本，按一下更新（只換程式檔，設定和資料不會動）");
            MaybePromptUpdate();
        }
        // Asked once per start, and only when nothing is running.
        void MaybePromptUpdate()
        {
            if (updateAvailable.Length == 0 || updatePrompted) return;
            if (proc != null || promptOpen || (perioProc != null && !perioProc.HasExited)) { updatePromptPending = true; return; }
            updatePrompted = true; promptOpen = true;
            DialogResult answer = MessageBox.Show(this, "健保附件工具有新版本（" + updateAvailable + "）。\n\n要現在更新嗎？只換程式檔，這台電腦的設定、密碼和資料都不會動。\n\n（按「否」之後，也可以隨時按右上角的「有新版本」更新。）", "健保附件工具：有新版本", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            promptOpen = false;
            if (answer == DialogResult.Yes)
                RunUpdate(true);
            else if (stalePromptPending) { stalePromptPending = false; MaybePromptStale(); }
        }

        void RunUpdate() { RunUpdate(false); }
        // confirmed: the person already said yes to the prompt above (the script then does not ask again).
        void RunUpdate(bool confirmed)
        {
            if (proc != null || !File.Exists(Path.Combine(baseDir, "update_program.ps1"))) return;
            if (perioProc != null && !perioProc.HasExited) { MessageBox.Show("牙周填表頁面還開著。請先關掉牙周填表（填表頁面會自動存檔），再按「更新程式」。", "健保附件工具"); return; }
            logBox.Clear(); stoppedByUser = false; lastError = ""; restartAfterUpdate = false; updateNote = "";
            installButton.Visible = false; statusLabel.Width = 744; hintLabel.Width = 744;
            SetRunning(true);
            SetStatus("正在檢查有沒有新版本…", Color.FromArgb(37, 99, 235));
            hintLabel.Text = "有新版本會先跳出視窗問你；只換程式檔，這台電腦的設定、密碼和資料都不會動。";
            try { proc = Launch("update_program.ps1", confirmed ? "-Yes" : ""); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        void SetRunning(bool running)
        {
            startButton.Enabled = !running; checkButton.Enabled = !running; stopButton.Enabled = running; installButton.Enabled = !running; updateButton.Enabled = !running;
            fromPicker.Enabled = !running; toPicker.Enabled = !running; practiceBox.Enabled = !running;
            // Moving stripes until a search run reports real progress (SetProgress).
            if (running) { busyBar.Style = ProgressBarStyle.Marquee; busyBar.MarqueeAnimationSpeed = 28; }
            busyBar.Visible = running && !pageReady;
            RefreshPageButton(running);
        }

        // review_session.json: what the last run found (run_attachment_review.ps1 -Resume).
        string SessionFile() { return Path.Combine(baseDir, "review_session.json"); }
        readonly ToolTip tips = new ToolTip();
        void RefreshPageButton(bool running)
        {
            if (running) { pageButton.Text = "重新開啟審核頁面"; pageButton.Enabled = pageReady; tips.SetToolTip(pageButton, "再打開一次這次的審核頁面"); return; }
            string info = SessionInfo();
            pageButton.Text = info == null ? "重新開啟審核頁面" : "繼續上次的審核";
            pageButton.Enabled = info != null;
            tips.SetToolTip(pageButton, info == null ? "還沒有找過片" : "不用重新找片，直接打開上次的審核頁面（" + info + "）。已經上傳的不會再出現，按過的確認／有誤會保留。");
        }
        // "11/21~11/27，11/28 18:15 找的", or null when there is no last run.
        string SessionInfo()
        {
            try
            {
                string f = SessionFile(); if (!File.Exists(f)) return null;
                string head = File.ReadAllText(f, Encoding.UTF8); if (head.Length > 400) head = head.Substring(0, 400);
                System.Text.RegularExpressions.Match a = System.Text.RegularExpressions.Regex.Match(head, "\"StartDate\":\\s*\"\\d{4}-(\\d\\d)-(\\d\\d)");
                System.Text.RegularExpressions.Match b = System.Text.RegularExpressions.Regex.Match(head, "\"EndDate\":\\s*\"\\d{4}-(\\d\\d)-(\\d\\d)");
                string when = File.GetLastWriteTime(f).ToString("MM/dd HH:mm");
                if (!a.Success || !b.Success) return when + " 找的";
                return "就診日期 " + a.Groups[1].Value + "/" + a.Groups[2].Value + "～" + b.Groups[1].Value + "/" + b.Groups[2].Value + "，" + when + " 找的";
            }
            catch { return null; }
        }

        // The AI settings window runs on its own; when it closes, the check runs
        // again (if nothing else is running) so the status line says where AI stands.
        void OpenAiSettings()
        {
            if (aiProc != null && !aiProc.HasExited) return;
            string script = Path.Combine(baseDir, "ai_settings.ps1");
            if (!File.Exists(script) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = PowerShell32;
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File \"" + script + "\"";
            psi.WorkingDirectory = baseDir; psi.UseShellExecute = false; psi.CreateNoWindow = true;
            try
            {
                aiProc = new Process(); aiProc.StartInfo = psi; aiProc.EnableRaisingEvents = true;
                aiProc.Exited += delegate { Post(delegate { aiButton.Enabled = true; if (proc == null) RunCheck(); }); };
                aiProc.Start(); aiButton.Enabled = false;
            }
            catch (Exception ex) { aiProc = null; MessageBox.Show("打不開 AI 設定：" + ex.Message, "健保附件工具"); }
        }

        // Same pattern as the AI settings: its own window; the check runs again when it closes.
        void OpenSiteSettings()
        {
            if (siteProc != null && !siteProc.HasExited) return;
            string script = Path.Combine(baseDir, "site_settings.ps1");
            if (!File.Exists(script) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = PowerShell32;
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File \"" + script + "\"";
            psi.WorkingDirectory = baseDir; psi.UseShellExecute = false; psi.CreateNoWindow = true;
            try
            {
                siteProc = new Process(); siteProc.StartInfo = psi; siteProc.EnableRaisingEvents = true;
                siteProc.Exited += delegate { Post(delegate { siteButton.Enabled = true; if (proc == null) RunCheck(); }); };
                siteProc.Start(); siteButton.Enabled = false;
            }
            catch (Exception ex) { siteProc = null; MessageBox.Show("打不開位置設定：" + ex.Message, "健保附件工具"); }
        }

        // Its own window; in 練習模式 it works on a copy.
        void OpenMakeList(bool remake)
        {
            if (listProc != null && !listProc.HasExited) return;
            string script = Path.Combine(baseDir, "make_list.ps1");
            if (!File.Exists(script) || !File.Exists(PowerShell32)) { ScriptsPresent(); return; }
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = PowerShell32;
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File \"" + script + "\"" + (remake ? " -Remake" : "") + (practiceBox.Checked ? " -Practice" : "");
            psi.WorkingDirectory = baseDir; psi.UseShellExecute = false; psi.CreateNoWindow = true;
            try
            {
                listProc = new Process(); listProc.StartInfo = psi; listProc.EnableRaisingEvents = true;
                listProc.Exited += delegate { Post(delegate { listButton.Enabled = remakeButton.Enabled = true; if (remake) StartStaleCheck(); }); };
                listProc.Start(); listButton.Enabled = remakeButton.Enabled = false;
            }
            catch (Exception ex) { listProc = null; listButton.Enabled = remakeButton.Enabled = true; MessageBox.Show("打不開" + (remake ? "重新產生" : "逐日寫入") + "上傳清單：" + ex.Message, "健保附件工具"); }
        }

        void StartResume()
        {
            if (proc != null || !ScriptsPresent()) return;
            string info = SessionInfo(); if (info == null) return;
            logBox.Clear(); pageReady = false; stoppedByUser = false; lastError = "";
            string args = "-Resume";
            if (practiceBox.Checked) args += " -SimulateUpload";
            SetRunning(true);
            SetStatus("繼續上次的審核…", Color.FromArgb(37, 99, 235));
            hintLabel.Text = "不重新找片，只到 Cooper 確認哪些已經上傳過（" + info + "）。" + (practiceBox.Checked ? "（練習模式：不會寫入 Cooper）" : "");
            try { proc = Launch("run_attachment_review.ps1", args); }
            catch (Exception ex) { SetRunning(false); SetStatus("無法啟動：" + ex.Message, Color.Firebrick); }
        }

        // The progress bar of a search run. The four steps share the bar by how
        // long they usually take; within a step it follows the "##progress" lines
        // the scripts print (done / total), and it never moves backwards.
        static readonly int[] StepFrom = { 0, 0, 35, 55, 90 }, StepTo = { 0, 35, 55, 90, 100 };
        static readonly string[] StepName = { "", "正在找 X 光片", "正在找口內照片", "正在找記錄表照片", "正在產生審核頁面" };
        bool aiReading;
        void SetProgress(int step, long done, long total, string detail)
        {
            if (step < 1 || step > 4) return;
            double f = total > 0 ? Math.Max(0.0, Math.Min(1.0, (double)done / total)) : 0;
            int pct = (int)Math.Round(StepFrom[step] + (StepTo[step] - StepFrom[step]) * f);
            if (busyBar.Style != ProgressBarStyle.Continuous) { busyBar.Style = ProgressBarStyle.Continuous; busyBar.Minimum = 0; busyBar.Maximum = 100; busyBar.Value = 0; }
            if (pct < busyBar.Value) pct = busyBar.Value;
            busyBar.Value = pct;
            string name = step == 3 && aiReading ? "正在用 AI 辨識新照片" : StepName[step];
            SetStatus("步驟 " + step + "／4：" + name + "…　" + pct + "%" + (detail.Length > 0 ? "（" + detail + "）" : ""), Color.FromArgb(37, 99, 235));
        }

        void OnLine(string line)
        {
            if (line.Trim() == "##restart") { restartAfterUpdate = true; return; }
            if (line.StartsWith("已經是最新版") || line.StartsWith("已取消")) updateNote = line.Trim();    // update_program.ps1: the launcher itself was replaced
            // Progress lines are for the bar, not for the message box.
            System.Text.RegularExpressions.Match pm = System.Text.RegularExpressions.Regex.Match(line, @"##progress (\d) (\d+) (\d+) ?(.*)$");
            if (pm.Success)
            {
                SetProgress(int.Parse(pm.Groups[1].Value), long.Parse(pm.Groups[2].Value), long.Parse(pm.Groups[3].Value), pm.Groups[4].Value.Trim());
                if (pm.Index == 0) return;
                line = line.Substring(0, pm.Index);
            }
            AppendLog(line);
            Color busy = Color.FromArgb(37, 99, 235);
            if (line.Contains("=== 找 X 光片")) { aiReading = false; SetProgress(1, 0, 0, ""); }
            else if (line.Contains("=== 找 90012C")) SetProgress(2, 0, 0, "");
            else if (line.Contains("=== 找記錄表")) SetProgress(3, 0, 0, "");
            else if (line.Contains("還沒辨識過") && line.Contains("送去 AI")) { aiReading = true; SetProgress(3, 0, 0, "第一次比較久"); }
            else if (line.Contains("待確認項目")) SetProgress(4, 0, 0, "");
            else if (line.Contains("自動上傳：")) SetStatus("正在自動上傳…", busy);
            else if (line.Contains("審核頁面已就緒"))
            {
                pageReady = true; pageButton.Enabled = true; busyBar.Visible = false;
                SetStatus("審核頁面已經開啟。這個視窗請保持開著。", Color.FromArgb(26, 127, 55));
                hintLabel.Text = "在瀏覽器的審核頁面確認圖片、按上傳。全部做完後，關掉這個視窗就結束。"
                    + (practiceBox.Checked ? "【練習模式：不會寫入 Cooper】" : "【正式模式：按上傳會真的寫入 Cooper】");
                Activate();
            }
            else if (line.Contains("執行中斷：") || line.Contains("請用 32-bit PowerShell")) lastError = line.Replace("執行中斷：", "");
            else if (line.Contains("有 ") && line.Contains("項還沒準備好")) lastError = line;
            else if (line.Contains("項可以自動處理")) autoFixable = true;
            else if (line.Contains("目前沒有 AI 辨識")) noAi = true;
        }
        // No API key: everything still works, the AI steps become manual checks.
        bool noAi;
        const string NoAiHint = "沒有 AI 的 API key 也能用：X 光片照常自動找；口內照片的健保卡姓名、根尖片術前／術後、記錄表照片改在審核頁面人工比對，牙周填表的 AI 初稿不能用。要用 AI，按上方「AI 設定」。";

        void OnExited(Process p)
        {
            if (p != proc) return;
            bool wasCheck = p.StartInfo.Arguments.Contains("check_setup.ps1");
            bool wasInstall = p.StartInfo.Arguments.Contains("install_prereqs.ps1");
            bool wasUpdate = p.StartInfo.Arguments.Contains("update_program.ps1");
            try { p.Dispose(); } catch { }
            proc = null;
            SetRunning(false);
            if (updatePromptPending) { updatePromptPending = false; Post(delegate { MaybePromptUpdate(); }); }    // after this run's result is on screen
            if (stalePromptPending) { stalePromptPending = false; Post(delegate { MaybePromptStale(); }); }
            if (stoppedByUser) return;
            if (wasInstall) { RunCheck(); return; }    // show where things stand now
            if (wasUpdate)
            {
                if (lastError.Length == 0) { updateAvailable = ""; updateButton.Text = "更新程式"; StyleButton(updateButton, Color.White, Blue, Color.Empty); tips.SetToolTip(updateButton, ""); }
                if (lastError.Length > 0) { SetStatus(lastError.Trim(), Color.Firebrick); hintLabel.Text = "程式沒有更新，照常可以使用。可以晚點再試，或把這個畫面拍給管理的人。"; return; }
                if (restartAfterUpdate)
                {
                    SetStatus("更新完成。", Color.FromArgb(26, 127, 55));
                    if (MessageBox.Show(this, "更新完成。健保附件工具這個視窗也換了新版，要重新開啟才會生效。\n\n要現在重新開啟嗎？", "健保附件工具", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        try { Process.Start(new ProcessStartInfo(Application.ExecutablePath) { WorkingDirectory = baseDir }); Close(); return; } catch { }
                    }
                    hintLabel.Text = "請關掉這個視窗再重新打開健保附件工具，新版才會生效。";
                    return;
                }
                if (updateNote.Length > 0) { SetStatus(updateNote, Color.FromArgb(26, 127, 55)); hintLabel.Text = "不用做任何事，照常使用。"; return; }
                RunCheck(); return;    // scripts updated: check the PC with them
            }
            if (wasCheck)
            {
                installButton.Visible = lastError.Length > 0 && autoFixable;
                statusLabel.Width = installButton.Visible ? installButton.Left - 30 : 744;
                hintLabel.Width = statusLabel.Width;
                if (lastError.Length > 0) { SetStatus("檢查完成：" + lastError.Trim(), Color.Firebrick); hintLabel.Text = autoFixable ? "按右邊「自動安裝缺少的元件」，程式會先列出要下載、安裝什麼再問你；其他項目照下面的說明處理。" : "下面標「缺少」的項目，照箭頭後面的說明處理，或把這個畫面拍給管理的人。"; }
                else if (noAi) { SetStatus("檢查完成：可以使用（沒有 AI 辨識，部分項目要人工比對）。", Color.FromArgb(26, 127, 55)); hintLabel.Text = NoAiHint; }
                else { SetStatus("檢查完成：這台電腦可以使用。", Color.FromArgb(26, 127, 55)); hintLabel.Text = "可以按「開始找片，開啟審核頁面」。"; }
            }
            else if (lastError.Length > 0) { SetStatus("沒有完成：" + lastError.Trim(), Color.Firebrick); hintLabel.Text = "可以先按「檢查這台電腦的設定」看是哪裡有問題；不知道怎麼處理時，把這個畫面拍給管理的人。"; }
            else if (pageReady) { SetStatus("已結束。", Color.DimGray); hintLabel.Text = "還沒審完的，可以按「繼續上次的審核」接著做（不用重新找片）；要找新的日期請按「開始」。"; }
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
            KillTree(findingProc); findingProc = null;
            KillTree(fillProc); fillProc = null;
            KillTree(sampleProc); sampleProc = null;
            staleTimer.Stop(); KillTree(staleProc); staleProc = null;
        }
    }
}
