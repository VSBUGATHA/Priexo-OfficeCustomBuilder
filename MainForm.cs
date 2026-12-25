using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeCustomBuilder
{
    public class MainForm : Form
    {
        private readonly Color AccentBlue = Color.FromArgb(0, 120, 212);
        private readonly Color BgLight = Color.FromArgb(245, 247, 250);
        private readonly Color CardBg = Color.White;
        private readonly Color CardActiveBg = Color.FromArgb(234, 243, 255);
        private readonly Color BorderGray = Color.FromArgb(215, 220, 228);

        private TabControl tabs;
        private TabPage tabMode;
        private TabPage tabVersion;
        private TabPage tabApps;
        private TabPage tabAction;
        private Control pnlTab4Standard;
        private Control pnlTab4Online;
        private RadioButton rbModeOnline;
        private Panel cardOnline;

        // M365 Online (3.3.14) controls hosted inside Tab 4 when M365 Online mode is selected
        private CheckBox chkOnlWord, chkOnlExcel, chkOnlPpt, chkOnlOutlook, chkOnlOneNote, chkOnlPublisher;
        private CheckBox chkOnlAccess, chkOnlVisio, chkOnlProject, chkOnlProofing, chkOnlTeams, chkOnlOneDrive;
        private RadioButton rbOnl64, rbOnl32;
        private ComboBox cmbOnlAction;
        private TextBox txtOnlFolder;
        private Label lblOnlOfflineStatus;
        private CheckBox chkOnlMatchOs, chkOnlMigrate, chkOnlFormats, chkOnlTelemetry;
        private Button btnOnlStart, btnOnlPreviewXml, btnOnlCancel;
        private ProgressBar prgOnl;
        private Label lblOnlStatus;
        private TextBox txtOnlLog;
        private CancellationTokenSource onlCts;
        private bool isOnlBusy = false;

        private Button btnBack;
        private Button btnNext;

        // Tab 1 controls
        private RadioButton rbModeInstall;
        private RadioButton rbModeCustom;
        private Panel cardInstall;
        private Panel cardCustom;
        private bool updatingMode = false;

        // Tab 2 controls
        private ComboBox cmbProduct;
        private RadioButton rbArch64;
        private RadioButton rbArch32;
        private ComboBox cmbLanguage;
        private ComboBox cmbChannel;
        private Label lblVersionPreview;

        // Tab 3 controls
        private readonly Dictionary<string, CheckBox> appCheckboxes = new Dictionary<string, CheckBox>();
        private Label lblAppsSummary;

        // Tab 4 controls
        private Label lblActionHeading;
        private Label lblSummary;
        private Panel pnlInstallOptions;
        private CheckBox chkAcceptEula;
        private CheckBox chkShowUi;
        private CheckBox chkDownloadFirst;
        private Panel pnlIsoOptions;
        private TextBox txtIsoPath;
        private Button btnBrowseIso;
        private TextBox txtVolumeLabel;
        private CheckBox chkCleanupStaging;
        private CheckBox chkVerifyIso;
        private CheckBox chkOpenFolder;
        private bool userEditedVolumeLabel = false;

        private Button btnPrimaryAction;
        private Button btnPreviewXml;
        private Button btnCancel;
        private ProgressBar progressBar;
        private Label lblStatus;
        private TextBox txtLog;

        private CancellationTokenSource cts;
        private bool isBusy = false;

        public MainForm()
        {
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            Text = "Priexo OfficeCustomBuilder";
            ClientSize = new Size(900, 720);
            MinimumSize = new Size(840, 660);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = BgLight;
            Icon = SystemIcons.Application;

            BuildUi();
            ApplyInitialDefaults();
            UpdateVersionPreview();
            UpdateAppsSummary();
            UpdateActionSummary();
            UpdateNavButtons();
        }

        private void BuildUi()
        {
            // DPI-safe header using TableLayoutPanel (no overlapping at 125%/150%!)
            TableLayoutPanel header = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = AccentBlue,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(20, 12, 20, 12)
            };
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            header.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Label lblTitle = new Label
            {
                Text = "Priexo OfficeCustomBuilder",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 15.5f, FontStyle.Bold),
                AutoSize = true,
                Margin = new Padding(0, 0, 0, 3)
            };
            Label lblSubtitle = new Label
            {
                Text = "Custom Microsoft Office downloader, offline UDF ISO builder & M365 Online installer.",
                ForeColor = Color.FromArgb(225, 240, 255),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(1, 0, 0, 0)
            };
            header.Controls.Add(lblTitle, 0, 0);
            header.Controls.Add(lblSubtitle, 0, 1);

            // DPI-safe footer
            Panel footer = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 56,
                BackColor = Color.White,
                Padding = new Padding(18, 10, 18, 10)
            };
            Panel footerLine = new Panel { Dock = DockStyle.Top, Height = 1, BackColor = BorderGray };

            Label lblFooterNote = new Label
            {
                Text = "Priexo OfficeCustomBuilder • Portable All-in-One • Built-in Microsoft ODT + Classic Setup Wizard",
                ForeColor = Color.FromArgb(100, 110, 122),
                AutoSize = true,
                UseMnemonic = false,
                Dock = DockStyle.Left,
                TextAlign = ContentAlignment.MiddleLeft
            };

            FlowLayoutPanel footerRight = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                WrapContents = false,
                BackColor = Color.Transparent,
                Padding = new Padding(0, 1, 0, 0)
            };

            btnNext = new Button
            {
                Text = "Next →",
                AutoSize = false,
                Size = new Size(108, 34),
                Margin = new Padding(10, 0, 0, 0),
                BackColor = AccentBlue,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnNext.FlatAppearance.BorderSize = 0;
            btnNext.Click += BtnNext_Click;

            btnBack = new Button
            {
                Text = "← Back",
                AutoSize = false,
                Size = new Size(104, 34),
                Margin = new Padding(0, 0, 0, 0),
                UseVisualStyleBackColor = true
            };
            btnBack.Click += (s, e) =>
            {
                if (tabs.SelectedIndex == 3 && rbModeOnline != null && rbModeOnline.Checked)
                {
                    tabs.SelectedIndex = 0;
                }
                else if (tabs.SelectedIndex > 0)
                {
                    tabs.SelectedIndex--;
                }
            };

            footerRight.Controls.Add(btnNext);
            footerRight.Controls.Add(btnBack);
            footer.Controls.Add(footerRight);
            footer.Controls.Add(lblFooterNote);
            footer.Controls.Add(footerLine);

            // Tabs
            tabs = new TabControl
            {
                Dock = DockStyle.Fill,
                Padding = new Point(18, 8)
            };
            tabs.SelectedIndexChanged += (s, e) =>
            {
                UpdateActionSummary();
                UpdateNavButtons();
            };
            tabs.Selecting += Tabs_Selecting;

            tabMode = new TabPage("1. Mode") { BackColor = BgLight, Padding = new Padding(18), AutoScroll = true };
            tabVersion = new TabPage("2. Office Version") { BackColor = BgLight, Padding = new Padding(18), AutoScroll = true };
            tabApps = new TabPage("3. Select Apps") { BackColor = BgLight, Padding = new Padding(18), AutoScroll = true };
            tabAction = new TabPage("4. Create ISO") { BackColor = BgLight, Padding = new Padding(16), AutoScroll = true };

            BuildTab1Mode();
            BuildTab2Version();
            BuildTab3Apps();
            BuildTab4Action();
            BuildTab5Online();

            tabs.TabPages.AddRange(new TabPage[] { tabMode, tabVersion, tabApps, tabAction });

            Controls.Add(tabs);
            Controls.Add(footer);
            Controls.Add(header);
        }

        private void BuildTab1Mode()
        {
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 3
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            // 2-column layout: Left = Choose what you want to do (Install / Custom), Right = M365 Online
            TableLayoutPanel twoCols = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 2,
                Margin = new Padding(0, 0, 0, 14)
            };
            twoCols.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 56f));
            twoCols.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44f));

            Label lblLeftHeading = new Label
            {
                Text = "Choose what you want to do",
                Font = new Font("Segoe UI", 12.25f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(2, 0, 12, 10)
            };
            Label lblRightHeading = new Label
            {
                Text = "M365 Online",
                Font = new Font("Segoe UI", 12.25f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(10, 0, 0, 10)
            };
            twoCols.Controls.Add(lblLeftHeading, 0, 0);
            twoCols.Controls.Add(lblRightHeading, 1, 0);

            // Left column cards stack
            TableLayoutPanel leftStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 2,
                Margin = new Padding(0, 0, 10, 0)
            };
            leftStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            cardInstall = BuildModeCard(
                "Install (Direct Installation on this PC)",
                "Downloads and directly installs your selected Office apps using the built-in deployment engine (requests Admin permission).",
                420,
                out rbModeInstall);
            rbModeInstall.CheckedChanged += (s, e) => { if (rbModeInstall.Checked) SetMode(BuilderMode.Install); };
            leftStack.Controls.Add(cardInstall, 0, 0);

            cardCustom = BuildModeCard(
                "Custom (Create Offline Installation ISO)",
                "Downloads Office offline files and builds a mountable UDF .iso with the built-in Setup.exe wizard (Install Now / Customize tree with red X icons).",
                420,
                out rbModeCustom);
            rbModeCustom.CheckedChanged += (s, e) => { if (rbModeCustom.Checked) SetMode(BuilderMode.CustomIso); };
            leftStack.Controls.Add(cardCustom, 0, 1);

            // Right column: M365 Online card
            cardOnline = new Panel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(16, 14, 16, 18),
                Margin = new Padding(8, 0, 0, 12),
                Cursor = Cursors.Hand
            };
            TableLayoutPanel onlineInner = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Color.Transparent,
                Padding = new Padding(0, 0, 0, 4)
            };
            onlineInner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            rbModeOnline = new RadioButton
            {
                Text = "M365 Online Installer (Custom)",
                Font = new Font("Segoe UI", 10.75f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(0, 0, 0, 8),
                BackColor = Color.Transparent
            };
            rbModeOnline.CheckedChanged += (s, e) => { if (rbModeOnline.Checked) SetMode(BuilderMode.M365Online); };

            Label lblOnlDesc = new Label
            {
                Text = "Integrated Microsoft 365 ProPlus Online Installer 3.3.14 workflow:\r\n\r\n" +
                       "• Word, Excel, PowerPoint, Outlook, OneNote, Publisher, Access\r\n" +
                       "• Visio Pro, Project Pro & Proofing Tools\r\n" +
                       "• MatchOS language + LanguagePack (en-US fallback)\r\n" +
                       "• MigrateArch & ForceAppShutdown\r\n" +
                       "• Default formats (.xlsx / .pptx) & Telemetry option\r\n" +
                       "• Online / Offline Install, Download (x86/x64) & Delete Cache",
                ForeColor = Color.FromArgb(62, 72, 86),
                AutoSize = true,
                MaximumSize = new Size(340, 0),
                UseMnemonic = false,
                Margin = new Padding(22, 0, 0, 10),
                BackColor = Color.Transparent
            };

            Label lblOnlJump = new Label
            {
                Text = "Click Next → to jump directly to 4. M365 Online.",
                ForeColor = AccentBlue,
                Font = new Font("Segoe UI", 8.75f, FontStyle.Italic),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(22, 0, 0, 0),
                BackColor = Color.Transparent
            };

            EventHandler pickOnline = (s, e) => rbModeOnline.Checked = true;
            cardOnline.Click += pickOnline;
            onlineInner.Click += pickOnline;
            lblOnlDesc.Click += pickOnline;
            lblOnlJump.Click += pickOnline;

            onlineInner.Controls.Add(rbModeOnline, 0, 0);
            onlineInner.Controls.Add(lblOnlDesc, 0, 1);
            onlineInner.Controls.Add(lblOnlJump, 0, 2);
            cardOnline.Controls.Add(onlineInner);

            twoCols.Controls.Add(leftStack, 0, 1);
            twoCols.Controls.Add(cardOnline, 1, 1);
            root.Controls.Add(twoCols, 0, 0);

            // Built-in engine status badge
            Panel cardEngine = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = Color.FromArgb(236, 249, 240),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(16, 12, 16, 12),
                Margin = new Padding(0, 4, 0, 10)
            };
            bool hasEngine = EmbeddedEngine.HasEmbeddedResources();
            Label lblEngine = new Label
            {
                AutoSize = true,
                UseMnemonic = false,
                Dock = DockStyle.Fill,
                ForeColor = hasEngine ? Color.FromArgb(16, 110, 56) : Color.FromArgb(180, 40, 40),
                Font = new Font("Segoe UI", 9.25f, FontStyle.Bold),
                Text = hasEngine
                    ? "✓ Self-Contained Engine Ready: Built-in Microsoft Office Deployment Engine + Classic Setup Wizard + Native UDF ISO Builder.\r\n    No external Office Tool Plus folder or runtime installation is required."
                    : "✗ Embedded engine resources missing. Please rebuild Priexo OfficeCustomBuilder.exe."
            };
            cardEngine.Controls.Add(lblEngine);
            root.Controls.Add(cardEngine, 0, 1);

            Label lblTip = new Label
            {
                Text = "Note: Microsoft Click-to-Run (C2R) offline packages always download the full suite payload (~4–5 GB).\r\nThe built-in Setup.exe wizard and ConfigForISO.xml ensure only your selected apps get installed.",
                ForeColor = Color.FromArgb(90, 100, 114),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(2, 6, 0, 0)
            };
            root.Controls.Add(lblTip, 0, 2);

            tabMode.Controls.Add(root);
        }

        private Panel BuildModeCard(string title, string description, int maxDescWidth, out RadioButton rb)
        {
            Panel card = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(16, 14, 16, 14),
                Margin = new Padding(0, 0, 0, 12),
                Cursor = Cursors.Hand
            };

            TableLayoutPanel inner = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Color.Transparent
            };
            inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            RadioButton localRb = new RadioButton
            {
                Text = title,
                Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(0, 0, 0, 6),
                BackColor = Color.Transparent
            };

            Label lblDesc = new Label
            {
                Text = description,
                ForeColor = Color.FromArgb(72, 82, 94),
                AutoSize = true,
                MaximumSize = new Size(maxDescWidth, 0),
                UseMnemonic = false,
                Margin = new Padding(22, 0, 0, 0),
                BackColor = Color.Transparent
            };

            EventHandler pick = (s, e) => localRb.Checked = true;
            card.Click += pick;
            inner.Click += pick;
            lblDesc.Click += pick;

            inner.Controls.Add(localRb, 0, 0);
            inner.Controls.Add(lblDesc, 0, 1);
            card.Controls.Add(inner);

            rb = localRb;
            return card;
        }

        public void SetMode(BuilderMode mode)
        {
            if (updatingMode) return;
            updatingMode = true;
            try
            {
                bool isInstall = (mode == BuilderMode.Install);
                bool isCustom = (mode == BuilderMode.CustomIso);
                bool isOnline = (mode == BuilderMode.M365Online);

                rbModeInstall.Checked = isInstall;
                rbModeCustom.Checked = isCustom;
                rbModeOnline.Checked = isOnline;

                cardInstall.BackColor = isInstall ? CardActiveBg : CardBg;
                cardCustom.BackColor = isCustom ? CardActiveBg : CardBg;
                cardOnline.BackColor = isOnline ? CardActiveBg : CardBg;

                if (isOnline)
                {
                    tabAction.Text = "4. M365 Online";
                }
                else if (isInstall)
                {
                    tabAction.Text = "4. Install";
                }
                else
                {
                    tabAction.Text = "4. Create ISO";
                }

                if (pnlTab4Standard != null) pnlTab4Standard.Visible = !isOnline;
                if (pnlTab4Online != null) pnlTab4Online.Visible = isOnline;

                lblActionHeading.Text = isInstall ? "Review & Install Office" : "Review & Create Offline ISO";
                pnlInstallOptions.Visible = isInstall;
                pnlIsoOptions.Visible = isCustom;
                btnPrimaryAction.Text = isInstall ? "Install Now" : "Create ISO";
                UpdateActionSummary();
            }
            finally
            {
                updatingMode = false;
            }
        }

        private void BuildTab2Version()
        {
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 3
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblHeading = new Label
            {
                Text = "Select Microsoft Office Version & Options",
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(2, 0, 0, 12)
            };
            root.Controls.Add(lblHeading, 0, 0);

            Panel card = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(20, 18, 20, 18)
            };

            TableLayoutPanel grid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 6
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58f));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42f));

            Label lblProd = new Label { Text = "Office Product / Edition:", Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
            cmbProduct = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 14) };
            foreach (OfficeProduct p in OfficeCatalog.Products) cmbProduct.Items.Add(p);
            cmbProduct.SelectedIndexChanged += (s, e) =>
            {
                OfficeProduct p = cmbProduct.SelectedItem as OfficeProduct;
                if (p != null) cmbChannel.SelectedItem = p.DefaultChannel;
                UpdateVolumeLabelSuggestion();
                UpdateVersionPreview();
            };
            grid.Controls.Add(lblProd, 0, 0);
            grid.SetColumnSpan(lblProd, 2);
            grid.Controls.Add(cmbProduct, 0, 1);
            grid.SetColumnSpan(cmbProduct, 2);

            Label lblArch = new Label { Text = "Architecture:", Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
            FlowLayoutPanel archFlow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 0, 0, 14) };
            rbArch64 = new RadioButton { Text = "64-bit (x64) — Recommended", AutoSize = true, Checked = true, Margin = new Padding(0, 0, 24, 0) };
            rbArch32 = new RadioButton { Text = "32-bit (x86)", AutoSize = true };
            rbArch64.CheckedChanged += (s, e) => { UpdateVolumeLabelSuggestion(); UpdateVersionPreview(); };
            rbArch32.CheckedChanged += (s, e) => { UpdateVolumeLabelSuggestion(); UpdateVersionPreview(); };
            archFlow.Controls.AddRange(new Control[] { rbArch64, rbArch32 });
            grid.Controls.Add(lblArch, 0, 2);
            grid.SetColumnSpan(lblArch, 2);
            grid.Controls.Add(archFlow, 0, 3);
            grid.SetColumnSpan(archFlow, 2);

            Label lblLang = new Label { Text = "Language:", Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 16, 4) };
            Label lblChan = new Label { Text = "Update Channel:", Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
            cmbLanguage = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 16, 16) };
            foreach (LanguageOption l in OfficeCatalog.Languages) cmbLanguage.Items.Add(l);
            cmbLanguage.SelectedIndexChanged += (s, e) => UpdateVersionPreview();

            cmbChannel = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 16) };
            foreach (string ch in OfficeCatalog.Channels) cmbChannel.Items.Add(ch);
            cmbChannel.SelectedIndexChanged += (s, e) => UpdateVersionPreview();

            grid.Controls.Add(lblLang, 0, 4);
            grid.Controls.Add(lblChan, 1, 4);
            grid.Controls.Add(cmbLanguage, 0, 5);
            grid.Controls.Add(cmbChannel, 1, 5);

            Panel previewBox = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = Color.FromArgb(240, 246, 255),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(12, 10, 12, 10),
                Margin = new Padding(0, 8, 0, 0)
            };
            lblVersionPreview = new Label
            {
                AutoSize = true,
                UseMnemonic = false,
                ForeColor = Color.FromArgb(0, 82, 155),
                Font = new Font("Consolas", 9.5f, FontStyle.Regular)
            };
            previewBox.Controls.Add(lblVersionPreview);

            TableLayoutPanel cardLayout = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 2 };
            cardLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            cardLayout.Controls.Add(grid, 0, 0);
            cardLayout.Controls.Add(previewBox, 0, 1);
            card.Controls.Add(cardLayout);

            root.Controls.Add(card, 0, 1);

            Label lblHint = new Label
            {
                Text = "Tip: Microsoft 365 retail products use 'Current' channel. Volume LTSC editions automatically switch to\ntheir matching PerpetualVL channel (e.g., PerpetualVL2024).",
                ForeColor = Color.FromArgb(90, 100, 114),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(2, 12, 0, 0)
            };
            root.Controls.Add(lblHint, 0, 2);

            tabVersion.Controls.Add(root);
        }

        private void BuildTab3Apps()
        {
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1,
                RowCount = 4
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblHeading = new Label
            {
                Text = "Select Default Office Apps to Include",
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold),
                AutoSize = true,
                Margin = new Padding(2, 0, 0, 10)
            };
            root.Controls.Add(lblHeading, 0, 0);

            FlowLayoutPanel presets = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, 10)
            };

            Button btnWepa = new Button { Text = "Word + Excel + PPT + Access", AutoSize = true, Height = 30, Padding = new Padding(8, 0, 8, 0) };
            btnWepa.Click += (s, e) =>
            {
                foreach (var item in OfficeCatalog.Apps)
                    appCheckboxes[item.Id].Checked = (item.Id == "Word" || item.Id == "Excel" || item.Id == "PowerPoint" || item.Id == "Access");
            };

            Button btnWep = new Button { Text = "Word + Excel + PowerPoint", AutoSize = true, Height = 30, Padding = new Padding(8, 0, 8, 0) };
            btnWep.Click += (s, e) =>
            {
                foreach (var item in OfficeCatalog.Apps)
                    appCheckboxes[item.Id].Checked = (item.Id == "Word" || item.Id == "Excel" || item.Id == "PowerPoint");
            };

            Button btnAll = new Button { Text = "Select All", AutoSize = true, Height = 30, Padding = new Padding(8, 0, 8, 0) };
            btnAll.Click += (s, e) => { foreach (var cb in appCheckboxes.Values) cb.Checked = true; };

            Button btnClear = new Button { Text = "Clear All", AutoSize = true, Height = 30, Padding = new Padding(8, 0, 8, 0) };
            btnClear.Click += (s, e) => { foreach (var cb in appCheckboxes.Values) cb.Checked = false; };

            presets.Controls.AddRange(new Control[] { btnWepa, btnWep, btnAll, btnClear });
            root.Controls.Add(presets, 0, 1);

            Panel card = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(18, 14, 18, 14),
                Margin = new Padding(0, 0, 0, 12)
            };

            TableLayoutPanel appGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2
            };
            appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
            appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));

            int half = (OfficeCatalog.Apps.Count + 1) / 2;
            appGrid.RowCount = half;
            for (int i = 0; i < OfficeCatalog.Apps.Count; i++)
            {
                OfficeAppItem item = OfficeCatalog.Apps[i];
                int col = (i < half) ? 0 : 1;
                int row = (i < half) ? i : (i - half);
                CheckBox cb = new CheckBox
                {
                    Text = item.DisplayName + "  (" + item.Description + ")",
                    Checked = item.DefaultChecked,
                    AutoSize = true,
                    UseMnemonic = false,
                    Margin = new Padding(4, 6, 12, 6),
                    Font = new Font("Segoe UI", 9.5f, item.DefaultChecked ? FontStyle.Bold : FontStyle.Regular)
                };
                cb.CheckedChanged += (s, e) =>
                {
                    cb.Font = new Font("Segoe UI", 9.5f, cb.Checked ? FontStyle.Bold : FontStyle.Regular);
                    UpdateVolumeLabelSuggestion();
                    UpdateAppsSummary();
                };
                appCheckboxes[item.Id] = cb;
                appGrid.Controls.Add(cb, col, row);
            }
            card.Controls.Add(appGrid);
            root.Controls.Add(card, 0, 2);

            Panel summaryBar = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(12, 10, 12, 10)
            };
            lblAppsSummary = new Label
            {
                AutoSize = true,
                MaximumSize = new Size(780, 0),
                UseMnemonic = false,
                ForeColor = Color.FromArgb(40, 50, 62),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular)
            };
            summaryBar.Controls.Add(lblAppsSummary);
            root.Controls.Add(summaryBar, 0, 3);

            tabApps.Controls.Add(root);
        }

        private void BuildTab4Action()
        {
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 6
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Heading
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Summary
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Mode Options
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Buttons
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Progress
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // Log

            lblActionHeading = new Label
            {
                Text = "Review & Create Offline ISO",
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(2, 0, 0, 8)
            };
            root.Controls.Add(lblActionHeading, 0, 0);

            Panel cardSummary = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(14, 10, 14, 10),
                Margin = new Padding(0, 0, 0, 10)
            };
            lblSummary = new Label
            {
                AutoSize = true,
                MaximumSize = new Size(790, 0),
                UseMnemonic = false,
                ForeColor = Color.FromArgb(35, 45, 58)
            };
            cardSummary.Controls.Add(lblSummary);
            root.Controls.Add(cardSummary, 0, 1);

            // Stacked options container
            Panel optionsHost = new Panel { Dock = DockStyle.Top, AutoSize = true, Margin = new Padding(0, 0, 0, 10) };

            pnlInstallOptions = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(14, 10, 14, 10)
            };
            FlowLayoutPanel installFlow = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
            chkAcceptEula = new CheckBox { Text = "Accept EULA automatically", Checked = true, AutoSize = true, Margin = new Padding(0, 4, 24, 4) };
            chkShowUi = new CheckBox { Text = "Show Microsoft Office installer UI", Checked = true, AutoSize = true, Margin = new Padding(0, 4, 24, 4) };
            chkDownloadFirst = new CheckBox { Text = "Download offline cache first before installing", Checked = false, AutoSize = true, Margin = new Padding(0, 4, 0, 4) };
            installFlow.Controls.AddRange(new Control[] { chkAcceptEula, chkShowUi, chkDownloadFirst });
            pnlInstallOptions.Controls.Add(installFlow);

            pnlIsoOptions = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = CardBg,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(14, 10, 14, 10)
            };
            TableLayoutPanel isoGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 5, RowCount = 2 };
            isoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            isoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            isoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            isoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            isoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 132f));

            Label lblIsoPath = new Label { Text = "ISO File:", AutoSize = true, Anchor = AnchorStyles.Left, Font = new Font("Segoe UI", 9f, FontStyle.Bold), Margin = new Padding(0, 0, 8, 6) };
            txtIsoPath = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 2, 8, 6) };
            btnBrowseIso = new Button { Text = "Browse...", AutoSize = true, Height = 26, Margin = new Padding(0, 0, 12, 6), Padding = new Padding(8, 0, 8, 0) };
            btnBrowseIso.Click += BtnBrowseIso_Click;
            Label lblVol = new Label { Text = "Label:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 6, 6) };
            txtVolumeLabel = new TextBox { Dock = DockStyle.Fill, MaxLength = 30, Margin = new Padding(0, 2, 0, 6) };
            txtVolumeLabel.TextChanged += (s, e) => { if (txtVolumeLabel.Focused) userEditedVolumeLabel = true; };

            isoGrid.Controls.Add(lblIsoPath, 0, 0);
            isoGrid.Controls.Add(txtIsoPath, 1, 0);
            isoGrid.Controls.Add(btnBrowseIso, 2, 0);
            isoGrid.Controls.Add(lblVol, 3, 0);
            isoGrid.Controls.Add(txtVolumeLabel, 4, 0);

            FlowLayoutPanel isoChks = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Margin = new Padding(0, 4, 0, 0) };
            chkCleanupStaging = new CheckBox { Text = "Clean up staging folder after ISO build", Checked = true, AutoSize = true, Margin = new Padding(0, 0, 20, 0) };
            chkVerifyIso = new CheckBox { Text = "Mount & verify ISO", Checked = true, AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 0, 20, 0) };
            chkOpenFolder = new CheckBox { Text = "Open folder when done", Checked = true, AutoSize = true };
            isoChks.Controls.AddRange(new Control[] { chkCleanupStaging, chkVerifyIso, chkOpenFolder });
            isoGrid.Controls.Add(isoChks, 0, 1);
            isoGrid.SetColumnSpan(isoChks, 5);
            pnlIsoOptions.Controls.Add(isoGrid);

            optionsHost.Controls.Add(pnlInstallOptions);
            optionsHost.Controls.Add(pnlIsoOptions);
            root.Controls.Add(optionsHost, 0, 2);

            // Action row
            TableLayoutPanel actionBar = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4, Margin = new Padding(0, 0, 0, 8) };
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            btnPrimaryAction = new Button
            {
                Text = "Create ISO",
                Size = new Size(165, 36),
                BackColor = AccentBlue,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 10, 0)
            };
            btnPrimaryAction.FlatAppearance.BorderSize = 0;
            btnPrimaryAction.Click += BtnPrimaryAction_Click;

            btnPreviewXml = new Button { Text = "Preview XML", Size = new Size(124, 36), Margin = new Padding(0, 0, 10, 0), UseVisualStyleBackColor = true };
            btnPreviewXml.Click += BtnPreviewXml_Click;

            btnCancel = new Button { Text = "Cancel", Size = new Size(92, 36), Enabled = false, Margin = new Padding(0, 0, 10, 0), UseVisualStyleBackColor = true };
            btnCancel.Click += (s, e) =>
            {
                if (cts != null && !cts.IsCancellationRequested)
                {
                    cts.Cancel();
                    AppendLog("Cancellation requested...");
                }
            };

            lblStatus = new Label
            {
                Text = "Ready.",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                UseMnemonic = false,
                ForeColor = Color.FromArgb(60, 72, 86),
                Font = new Font("Segoe UI", 9f, FontStyle.Bold)
            };

            actionBar.Controls.Add(btnPrimaryAction, 0, 0);
            actionBar.Controls.Add(btnPreviewXml, 1, 0);
            actionBar.Controls.Add(btnCancel, 2, 0);
            actionBar.Controls.Add(lblStatus, 3, 0);
            root.Controls.Add(actionBar, 0, 3);

            progressBar = new ProgressBar { Dock = DockStyle.Top, Height = 14, Margin = new Padding(0, 0, 0, 8), Style = ProgressBarStyle.Blocks, Value = 0 };
            root.Controls.Add(progressBar, 0, 4);

            txtLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(24, 28, 34),
                ForeColor = Color.FromArgb(220, 232, 245),
                Font = new Font("Consolas", 8.75f, FontStyle.Regular)
            };
            root.Controls.Add(txtLog, 0, 5);

            pnlTab4Standard = root;
            tabAction.Controls.Add(root);
        }

        private void ApplyInitialDefaults()
        {
            cmbProduct.SelectedIndex = 0; // Microsoft 365 Apps for Enterprise
            cmbLanguage.SelectedIndex = 0; // en-us
            txtIsoPath.Text = OfficeCore.GetDefaultIsoPath();
            SetMode(BuilderMode.CustomIso);
            UpdateVolumeLabelSuggestion();
        }

        private void UpdateVolumeLabelSuggestion()
        {
            if (userEditedVolumeLabel || txtVolumeLabel == null || cmbProduct == null) return;
            OfficeProduct p = cmbProduct.SelectedItem as OfficeProduct;
            if (p == null) return;
            List<string> incl = GetSelectedApps(true);
            string arch = rbArch64 != null && rbArch64.Checked ? "64" : "32";
            txtVolumeLabel.Text = OfficeCatalog.SuggestVolumeLabel(p, incl, arch);
        }

        private void UpdateVersionPreview()
        {
            if (lblVersionPreview == null || cmbProduct == null) return;
            OfficeProduct p = cmbProduct.SelectedItem as OfficeProduct;
            LanguageOption l = cmbLanguage.SelectedItem as LanguageOption;
            string ch = cmbChannel.SelectedItem as string;
            string ed = (rbArch64 != null && rbArch64.Checked) ? "64" : "32";
            if (p == null || l == null || string.IsNullOrEmpty(ch)) return;
            lblVersionPreview.Text = string.Format("ProductID: {0}  |  Arch: {1}-bit  |  Channel: {2}  |  Lang: {3}", p.ProductId, ed, ch, l.Code);
        }

        private List<string> GetSelectedApps(bool included)
        {
            List<string> list = new List<string>();
            foreach (OfficeAppItem item in OfficeCatalog.Apps)
            {
                CheckBox cb;
                if (appCheckboxes.TryGetValue(item.Id, out cb) && cb.Checked == included)
                {
                    list.Add(item.Id);
                }
            }
            return list;
        }

        private void UpdateAppsSummary()
        {
            if (lblAppsSummary == null) return;
            List<string> incl = GetSelectedApps(true);
            List<string> excl = GetSelectedApps(false);
            if (incl.Count == 0)
            {
                lblAppsSummary.ForeColor = Color.FromArgb(180, 40, 40);
                lblAppsSummary.Text = "Please select at least 1 app to include.";
            }
            else
            {
                lblAppsSummary.ForeColor = Color.FromArgb(40, 50, 62);
                lblAppsSummary.Text = string.Format("Included ({0}): {1}\r\nExcluded ({2}): {3}",
                    incl.Count, string.Join(", ", incl),
                    excl.Count, excl.Count > 0 ? string.Join(", ", excl) : "None");
            }
        }

        private BuildOptions CollectOptions()
        {
            OfficeProduct p = cmbProduct.SelectedItem as OfficeProduct;
            LanguageOption l = cmbLanguage.SelectedItem as LanguageOption;
            string ch = cmbChannel.SelectedItem as string;

            return new BuildOptions
            {
                Mode = rbModeInstall.Checked ? BuilderMode.Install : BuilderMode.CustomIso,
                Product = p,
                Edition = rbArch64.Checked ? "64" : "32",
                Channel = string.IsNullOrEmpty(ch) ? (p != null ? p.DefaultChannel : "Current") : ch,
                LanguageCode = l != null ? l.Code : "en-us",
                IncludedApps = GetSelectedApps(true),
                ExcludedApps = GetSelectedApps(false),
                AcceptEula = chkAcceptEula.Checked,
                ShowInstallerUi = chkShowUi.Checked,
                DownloadFirst = chkDownloadFirst.Checked,
                OutputIsoPath = txtIsoPath.Text.Trim(),
                VolumeLabel = txtVolumeLabel.Text.Trim(),
                CleanupStaging = chkCleanupStaging.Checked,
                VerifyIsoAfterBuild = chkVerifyIso.Checked,
                OpenFolderWhenDone = chkOpenFolder.Checked
            };
        }

        private void UpdateActionSummary()
        {
            if (lblSummary == null) return;
            BuildOptions opt = CollectOptions();
            string modeLabel = opt.Mode == BuilderMode.Install ? "Direct Install on this PC" : "Custom Offline ISO (with Classic Setup.exe Wizard)";
            string prodLabel = opt.Product != null ? opt.Product.DisplayName + " (" + opt.Product.ProductId + ")" : "-";
            string incl = opt.IncludedApps.Count > 0 ? string.Join(", ", opt.IncludedApps) : "(None selected!)";
            lblSummary.Text = string.Format(
                "Mode: {0}\r\nOffice: {1}  |  {2}-bit  |  {3}  |  {4}\r\nDefault Apps ({5}): {6}",
                modeLabel, prodLabel, opt.Edition, opt.Channel, opt.LanguageCode,
                opt.IncludedApps.Count, incl);
        }

        private void UpdateNavButtons()
        {
            bool busy = isBusy || isOnlBusy;
            btnBack.Enabled = !busy && tabs.SelectedIndex > 0;
            btnNext.Visible = (tabs.SelectedIndex < 3);
            btnNext.Enabled = !busy;
        }

        private void Tabs_Selecting(object sender, TabControlCancelEventArgs e)
        {
            if ((isBusy || isOnlBusy) && e.TabPageIndex != 3) e.Cancel = true;
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (tabs.SelectedIndex == 0 && rbModeOnline != null && rbModeOnline.Checked)
            {
                tabs.SelectedIndex = 3;
                return;
            }
            if (tabs.SelectedIndex == 2 && GetSelectedApps(true).Count == 0)
            {
                MessageBox.Show("Please select at least one Office app to include.", "No Apps Selected", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (tabs.SelectedIndex < tabs.TabCount - 1) tabs.SelectedIndex++;
        }

        private void BtnBrowseIso_Click(object sender, EventArgs e)
        {
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Save Office Custom ISO As";
                sfd.Filter = "ISO Image (*.iso)|*.iso";
                sfd.DefaultExt = "iso";
                string currentDir = Path.GetDirectoryName(txtIsoPath.Text);
                if (!string.IsNullOrEmpty(currentDir) && Directory.Exists(currentDir)) sfd.InitialDirectory = currentDir;
                sfd.FileName = Path.GetFileName(txtIsoPath.Text);
                if (sfd.ShowDialog(this) == DialogResult.OK) txtIsoPath.Text = sfd.FileName;
            }
        }

        private void BtnPreviewXml_Click(object sender, EventArgs e)
        {
            BuildOptions opt = CollectOptions();
            string xml = OfficeCore.GenerateConfigXml(opt, "16.0.xxxxx.xxxxx", null, true);

            Form dlg = new Form
            {
                Text = "Preview ConfigForISO.xml",
                Size = new Size(600, 440),
                StartPosition = FormStartPosition.CenterParent,
                MinimizeBox = false,
                MaximizeBox = false
            };
            TextBox tb = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                Dock = DockStyle.Fill,
                Font = new Font("Consolas", 9.5f),
                Text = xml
            };
            Button btnClose = new Button { Text = "Close", Dock = DockStyle.Bottom, Height = 36 };
            btnClose.Click += (s, ev) => dlg.Close();
            dlg.Controls.Add(tb);
            dlg.Controls.Add(btnClose);
            dlg.ShowDialog(this);
        }

        private void SetBusy(bool busy, string statusText, bool marquee)
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action(() => SetBusy(busy, statusText, marquee)));
                return;
            }
            isBusy = busy;
            btnPrimaryAction.Enabled = !busy;
            btnPreviewXml.Enabled = !busy;
            btnCancel.Enabled = busy;
            UpdateNavButtons();
            lblStatus.Text = statusText;
            progressBar.Style = marquee ? ProgressBarStyle.Marquee : ProgressBarStyle.Blocks;
            if (!marquee) progressBar.Value = busy ? 0 : 100;
        }

        private void AppendLog(string message)
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action(() => AppendLog(message)));
                return;
            }
            txtLog.AppendText(string.Format("[{0:HH:mm:ss}] {1}{2}", DateTime.Now, message, Environment.NewLine));
        }

        private void SetStatus(string statusText)
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action(() => SetStatus(statusText)));
                return;
            }
            lblStatus.Text = statusText;
        }

        private bool IsRunningAsAdmin()
        {
            try { return new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator); }
            catch { return false; }
        }

        private async void BtnPrimaryAction_Click(object sender, EventArgs e)
        {
            BuildOptions opt = CollectOptions();
            if (!EmbeddedEngine.HasEmbeddedResources())
            {
                MessageBox.Show("Built-in engine resources are missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (opt.IncludedApps.Count == 0)
            {
                MessageBox.Show("Please select at least one Office app in Tab 3.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (opt.Mode == BuilderMode.CustomIso)
            {
                if (string.IsNullOrWhiteSpace(opt.OutputIsoPath) || !opt.OutputIsoPath.EndsWith(".iso", StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("Please choose a valid .iso output file path.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (File.Exists(opt.OutputIsoPath))
                {
                    if (MessageBox.Show("The file already exists:\n" + opt.OutputIsoPath + "\n\nOverwrite it?", "Overwrite ISO?",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                }
            }

            txtLog.Clear();
            cts = new CancellationTokenSource();
            if (opt.Mode == BuilderMode.Install) await RunInstallAsync(opt, cts.Token);
            else await RunCreateIsoAsync(opt, cts.Token);
        }

        private async Task RunInstallAsync(BuildOptions opt, CancellationToken token)
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "PriexoOfficeCustomBuilder_Install_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
            SetBusy(true, "Preparing installer...", true);
            try
            {
                Directory.CreateDirectory(tempDir);
                string setupExe = Path.Combine(tempDir, "setup.exe");
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.OdtResourceName, setupExe);
                AppendLog("Extracted built-in Microsoft Office Deployment Engine.");

                string srcPath = null;
                if (opt.DownloadFirst)
                {
                    string dlXmlPath = Path.Combine(tempDir, "download.xml");
                    File.WriteAllText(dlXmlPath, OfficeCore.GenerateDownloadXml(opt, tempDir));
                    AppendLog("Downloading Office offline files first...");
                    SetStatus("Downloading Office files...");
                    int dlCode = await Task.Run(() => OfficeCore.RunProcess(setupExe, "/download \"" + dlXmlPath + "\"", tempDir, false, AppendLog, token), token);
                    if (dlCode != 0) throw new InvalidOperationException("Download failed with exit code " + dlCode);
                    srcPath = tempDir;
                }

                string cfgPath = Path.Combine(tempDir, "install.xml");
                string ver = srcPath != null ? OfficeCore.DetectDownloadedVersion(srcPath) : string.Empty;
                File.WriteAllText(cfgPath, OfficeCore.GenerateConfigXml(opt, ver, srcPath, true));
                AppendLog("Generated install.xml for: " + string.Join(", ", opt.IncludedApps));

                SetStatus("Installing Office...");
                bool elevate = !IsRunningAsAdmin();
                if (elevate) AppendLog("Requesting Administrator permission (UAC)...");

                int exitCode = await Task.Run(() => OfficeCore.RunProcess(setupExe, "/configure \"" + cfgPath + "\"", tempDir, elevate, AppendLog, token), token);
                AppendLog("Installer exited with code: " + exitCode);

                if (exitCode == 0)
                {
                    SetBusy(false, "Completed.", false);
                    MessageBox.Show("Office installation finished successfully!", "Done", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    SetBusy(false, "Exited with code " + exitCode, false);
                    progressBar.Value = 0;
                    MessageBox.Show("Installer exited with code " + exitCode + ". Check the log for details.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (OperationCanceledException)
            {
                AppendLog("Operation cancelled by user.");
                SetBusy(false, "Cancelled.", false);
                progressBar.Value = 0;
            }
            catch (Exception ex)
            {
                AppendLog("ERROR: " + ex.Message);
                SetBusy(false, "Failed.", false);
                progressBar.Value = 0;
                MessageBox.Show("Installation failed:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                OfficeCore.SafeDeleteDirectory(tempDir, null);
            }
        }

        private async Task RunCreateIsoAsync(BuildOptions opt, CancellationToken token)
        {
            string outDir = Path.GetDirectoryName(opt.OutputIsoPath);
            string stagingRoot = Path.Combine(outDir, "_OfficeISO_Staging_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
            string isoRoot = Path.Combine(stagingRoot, "iso_root");
            string downloadXmlPath = Path.Combine(stagingRoot, "download.xml");

            SetBusy(true, "Preparing built-in engine...", true);
            System.Windows.Forms.Timer sizeTimer = new System.Windows.Forms.Timer { Interval = 3000 };
            bool downloading = false;
            sizeTimer.Tick += (s, e) =>
            {
                if (downloading)
                {
                    long bytes = OfficeCore.GetDirectorySize(Path.Combine(isoRoot, "Office"));
                    SetStatus(string.Format("Downloading... ({0:0.00} GB)", bytes / 1073741824.0));
                }
            };

            try
            {
                Directory.CreateDirectory(isoRoot);
                string downloaderExe = Path.Combine(stagingRoot, "downloader", "setup.exe");
                string odtPath = Path.Combine(isoRoot, "files", "setup.exe");
                string wizardPath = Path.Combine(isoRoot, "Setup.exe");
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.OdtResourceName, downloaderExe);
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.OdtResourceName, odtPath);
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.WizardResourceName, wizardPath);
                AppendLog("Extracted built-in Microsoft ODT engine & Classic Setup.exe Wizard.");

                File.WriteAllText(downloadXmlPath, OfficeCore.GenerateDownloadXml(opt, isoRoot));
                AppendLog("Downloading Office offline files from Microsoft CDN (" + opt.Product.ProductId + ", " + opt.Edition + "-bit, " + opt.Channel + ", " + opt.LanguageCode + ")...");
                SetStatus("Downloading Office files...");
                downloading = true;
                sizeTimer.Start();

                int dlCode = await Task.Run(() => OfficeCore.RunProcess(downloaderExe, "/download \"" + downloadXmlPath + "\"", stagingRoot, false, AppendLog, token), token);
                downloading = false;
                sizeTimer.Stop();

                if (dlCode != 0) throw new InvalidOperationException("Microsoft ODT /download failed with exit code " + dlCode);

                long officeBytes = OfficeCore.GetDirectorySize(Path.Combine(isoRoot, "Office"));
                AppendLog(string.Format("Download complete! Payload size: {0:0.00} GB", officeBytes / 1073741824.0));

                string ver = OfficeCore.DetectDownloadedVersion(isoRoot);
                AppendLog("Detected Office version: " + (string.IsNullOrEmpty(ver) ? "(unknown)" : ver));

                File.WriteAllText(Path.Combine(isoRoot, "product.ini"), OfficeCore.GenerateProductIni(opt, ver));
                File.WriteAllText(Path.Combine(isoRoot, "ConfigForISO.xml"), OfficeCore.GenerateConfigXml(opt, ver, null, true));
                File.WriteAllText(Path.Combine(isoRoot, "Setup.bat"), OfficeCore.GenerateSetupBat());
                File.WriteAllText(Path.Combine(isoRoot, "README.txt"), OfficeCore.GenerateReadme(opt, ver));
                AppendLog("Generated product.ini, ConfigForISO.xml, Setup.bat, and README.txt.");

                SetStatus("Building UDF ISO...");
                await Task.Run(() => OfficeCore.CreateUdfIso(isoRoot, opt.OutputIsoPath, opt.VolumeLabel, AppendLog, token), token);

                if (opt.VerifyIsoAfterBuild)
                {
                    SetStatus("Verifying ISO...");
                    AppendLog("Mounting & verifying ISO...");
                    bool ok = await Task.Run(() => OfficeCore.VerifyIsoMount(opt.OutputIsoPath, AppendLog, token), token);
                    if (!ok) AppendLog("WARNING: ISO mount verification reported an issue.");
                }

                if (opt.CleanupStaging && Directory.Exists(stagingRoot))
                {
                    SetStatus("Cleaning up staging folder...");
                    AppendLog("Deleting staging folder: " + stagingRoot);
                    bool cleaned = await Task.Run(() => OfficeCore.SafeDeleteDirectory(stagingRoot, AppendLog));
                    if (cleaned) AppendLog("Staging folder cleaned up.");
                }

                SetBusy(false, "ISO Ready!", false);
                AppendLog("ALL DONE! Output ISO: " + opt.OutputIsoPath);

                if (opt.OpenFolderWhenDone && File.Exists(opt.OutputIsoPath))
                {
                    Process.Start("explorer.exe", "/select,\"" + opt.OutputIsoPath + "\"");
                }

                MessageBox.Show(
                    "Offline installation ISO created successfully!\n\n" + opt.OutputIsoPath +
                    "\n\nMount the ISO and run Setup.exe to choose Install Now or Customize.",
                    "ISO Created", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (OperationCanceledException)
            {
                downloading = false;
                sizeTimer.Stop();
                AppendLog("Operation cancelled by user. Staging folder kept at: " + stagingRoot);
                SetBusy(false, "Cancelled.", false);
                progressBar.Value = 0;
            }
            catch (Exception ex)
            {
                downloading = false;
                sizeTimer.Stop();
                AppendLog("ERROR: " + ex.Message);
                SetBusy(false, "Failed.", false);
                progressBar.Value = 0;
                MessageBox.Show("Failed to create ISO:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                sizeTimer.Dispose();
            }
        }

        private void BuildTab5Online()
        {
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 6
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // heading
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // apps card
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // options card
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // action bar
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // progress
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // log

            TableLayoutPanel headRow = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Margin = new Padding(0, 0, 0, 6) };
            headRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            headRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            Label lblHeading = new Label
            {
                Text = "Microsoft 365 ProPlus — Online Installer (Custom)",
                Font = new Font("Segoe UI", 11.75f, FontStyle.Bold),
                AutoSize = true,
                UseMnemonic = false,
                Margin = new Padding(2, 2, 0, 0)
            };

            FlowLayoutPanel presetFlow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            Button btnOnlDef = new Button { Text = "W / E / P", AutoSize = true, Height = 26, Padding = new Padding(6, 0, 6, 0) };
            btnOnlDef.Click += (s, e) => SetOnlinePresets(false, true);
            Button btnOnlAll = new Button { Text = "All", AutoSize = true, Height = 26, Padding = new Padding(6, 0, 6, 0) };
            btnOnlAll.Click += (s, e) => SetOnlinePresets(true, false);
            Button btnOnlNone = new Button { Text = "None", AutoSize = true, Height = 26, Padding = new Padding(6, 0, 6, 0) };
            btnOnlNone.Click += (s, e) => SetOnlinePresets(false, false);
            presetFlow.Controls.AddRange(new Control[] { btnOnlDef, btnOnlAll, btnOnlNone });

            headRow.Controls.Add(lblHeading, 0, 0);
            headRow.Controls.Add(presetFlow, 1, 0);
            root.Controls.Add(headRow, 0, 0);

            // Apps card (3 columns x 4 rows — matches Office 365 Setup.cmd options!)
            Panel cardApps = new Panel { Dock = DockStyle.Top, AutoSize = true, BackColor = CardBg, BorderStyle = BorderStyle.FixedSingle, Padding = new Padding(12, 6, 12, 6), Margin = new Padding(0, 0, 0, 6) };
            TableLayoutPanel appGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, RowCount = 4 };
            appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.3f));
            appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.3f));
            appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.4f));

            chkOnlWord = MakeOnlChk("Word", true);
            chkOnlExcel = MakeOnlChk("Excel", true);
            chkOnlPpt = MakeOnlChk("PowerPoint", true);
            chkOnlOutlook = MakeOnlChk("Outlook", false);
            chkOnlOneNote = MakeOnlChk("OneNote", false);
            chkOnlPublisher = MakeOnlChk("Publisher", false);
            chkOnlAccess = MakeOnlChk("Access", false);
            chkOnlVisio = MakeOnlChk("Visio Pro", false);
            chkOnlProject = MakeOnlChk("Project Pro", false);
            chkOnlProofing = MakeOnlChk("Proofing Tools", false);
            chkOnlTeams = MakeOnlChk("Microsoft Teams", false);
            chkOnlOneDrive = MakeOnlChk("Microsoft OneDrive", false);

            appGrid.Controls.Add(chkOnlWord, 0, 0);
            appGrid.Controls.Add(chkOnlExcel, 1, 0);
            appGrid.Controls.Add(chkOnlPpt, 2, 0);
            appGrid.Controls.Add(chkOnlOutlook, 0, 1);
            appGrid.Controls.Add(chkOnlOneNote, 1, 1);
            appGrid.Controls.Add(chkOnlPublisher, 2, 1);
            appGrid.Controls.Add(chkOnlAccess, 0, 2);
            appGrid.Controls.Add(chkOnlVisio, 1, 2);
            appGrid.Controls.Add(chkOnlProject, 2, 2);
            appGrid.Controls.Add(chkOnlProofing, 0, 3);
            appGrid.Controls.Add(chkOnlTeams, 1, 3);
            appGrid.Controls.Add(chkOnlOneDrive, 2, 3);
            cardApps.Controls.Add(appGrid);
            root.Controls.Add(cardApps, 0, 1);

            // Options card
            Panel cardOpts = new Panel { Dock = DockStyle.Top, AutoSize = true, BackColor = CardBg, BorderStyle = BorderStyle.FixedSingle, Padding = new Padding(12, 6, 12, 6), Margin = new Padding(0, 0, 0, 6) };
            TableLayoutPanel optGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4, RowCount = 4 };
            optGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            optGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            optGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            optGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            Label lblOnlAction = new Label { Text = "Action:", Font = new Font("Segoe UI", 9f, FontStyle.Bold), AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 8, 6) };
            cmbOnlAction = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(0, 1, 16, 6) };
            cmbOnlAction.Items.AddRange(new object[]
            {
                "Online / Offline Install (auto-detects offline files)",
                "Download Offline Files (Selected Arch)",
                "Download Offline Files (x86 + x64)",
                "Delete Offline Files"
            });
            cmbOnlAction.SelectedIndex = 0;

            FlowLayoutPanel archFlow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 1, 0, 4) };
            rbOnl64 = new RadioButton { Text = "64-bit", AutoSize = true, Checked = Environment.Is64BitOperatingSystem, Margin = new Padding(0, 0, 10, 0) };
            rbOnl32 = new RadioButton { Text = "32-bit", AutoSize = true, Checked = !Environment.Is64BitOperatingSystem };
            archFlow.Controls.AddRange(new Control[] { rbOnl64, rbOnl32 });

            optGrid.Controls.Add(lblOnlAction, 0, 0);
            optGrid.Controls.Add(cmbOnlAction, 1, 0);
            optGrid.Controls.Add(archFlow, 2, 0);
            optGrid.SetColumnSpan(archFlow, 2);

            Label lblFolder = new Label { Text = "Cache Dir:", Font = new Font("Segoe UI", 9f, FontStyle.Bold), AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 8, 6) };
            txtOnlFolder = new TextBox { Dock = DockStyle.Fill, Text = OfficeCore.GetDefaultOnlineCacheFolder(), Margin = new Padding(0, 2, 8, 6) };
            txtOnlFolder.TextChanged += (s, e) => UpdateOnlineCacheStatus();
            Button btnOnlBrowse = new Button { Text = "Browse...", AutoSize = true, Height = 26, Padding = new Padding(6, 0, 6, 0), Margin = new Padding(0, 0, 8, 6) };
            btnOnlBrowse.Click += (s, e) =>
            {
                using (FolderBrowserDialog fbd = new FolderBrowserDialog())
                {
                    fbd.Description = "Select folder for M365 Online Installer offline cache files";
                    if (Directory.Exists(txtOnlFolder.Text)) fbd.SelectedPath = txtOnlFolder.Text;
                    if (fbd.ShowDialog(this) == DialogResult.OK) txtOnlFolder.Text = fbd.SelectedPath;
                }
            };
            lblOnlOfflineStatus = new Label { AutoSize = true, Anchor = AnchorStyles.Left, UseMnemonic = false, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), Margin = new Padding(0, 0, 0, 6) };

            optGrid.Controls.Add(lblFolder, 0, 1);
            optGrid.Controls.Add(txtOnlFolder, 1, 1);
            optGrid.Controls.Add(btnOnlBrowse, 2, 1);
            optGrid.Controls.Add(lblOnlOfflineStatus, 3, 1);

            FlowLayoutPanel flagFlow = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Margin = new Padding(0, 2, 0, 0) };
            chkOnlMatchOs = new CheckBox { Text = "Match Windows language (Fallback: en-US) + LanguagePack", Checked = true, AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 2, 18, 2) };
            chkOnlMigrate = new CheckBox { Text = "MigrateArch & ForceAppShutdown", Checked = true, AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 2, 18, 2) };
            chkOnlFormats = new CheckBox { Text = "Default formats (.xlsx / .pptx)", Checked = true, AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 2, 18, 2) };
            chkOnlTelemetry = new CheckBox { Text = "Disable Office Telemetry (reg)", Checked = false, AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 2, 0, 2) };
            flagFlow.Controls.AddRange(new Control[] { chkOnlMatchOs, chkOnlMigrate, chkOnlFormats, chkOnlTelemetry });

            optGrid.Controls.Add(flagFlow, 0, 2);
            optGrid.SetColumnSpan(flagFlow, 4);

            Label lblOnlNote = new Label
            {
                Text = "Powered by built-in Microsoft ODT setup.exe (Lync, Groove, Bing automatically excluded).",
                ForeColor = Color.FromArgb(95, 105, 118),
                AutoSize = true,
                UseMnemonic = false,
                Font = new Font("Segoe UI", 8.25f),
                Margin = new Padding(0, 4, 0, 0)
            };
            optGrid.Controls.Add(lblOnlNote, 0, 3);
            optGrid.SetColumnSpan(lblOnlNote, 4);

            cardOpts.Controls.Add(optGrid);
            root.Controls.Add(cardOpts, 0, 2);

            // Action row
            TableLayoutPanel bar = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4, Margin = new Padding(0, 0, 0, 6) };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            btnOnlStart = new Button
            {
                Text = "Start",
                Size = new Size(140, 34),
                BackColor = AccentBlue,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, 10, 0)
            };
            btnOnlStart.FlatAppearance.BorderSize = 0;
            btnOnlStart.Click += BtnOnlStart_Click;

            btnOnlPreviewXml = new Button { Text = "Preview XML", Size = new Size(118, 34), Margin = new Padding(0, 0, 10, 0), UseVisualStyleBackColor = true };
            btnOnlPreviewXml.Click += (s, e) =>
            {
                M365OnlineOptions o = CollectOnlineOptions();
                string src = (o.Action == OnlineInstallerAction.Install && OfficeCore.HasOfflineStreamFiles(o.OfflineFolder)) ? o.OfflineFolder : null;
                bool forDl = (o.Action == OnlineInstallerAction.DownloadBoth || o.Action == OnlineInstallerAction.DownloadSelectedArch);
                string xml = OfficeCore.GenerateOnlineInstallerXml(o, o.Edition, forDl, src);
                ShowXmlDialog("Preview Office 365 Setup Config.xml", xml);
            };

            btnOnlCancel = new Button { Text = "Cancel", Size = new Size(88, 34), Enabled = false, Margin = new Padding(0, 0, 10, 0), UseVisualStyleBackColor = true };
            btnOnlCancel.Click += (s, e) => { if (onlCts != null && !onlCts.IsCancellationRequested) { onlCts.Cancel(); AppendOnlLog("Cancellation requested..."); } };

            lblOnlStatus = new Label { Text = "Ready.", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, UseMnemonic = false, ForeColor = Color.FromArgb(60, 72, 86), Font = new Font("Segoe UI", 9f, FontStyle.Bold) };

            bar.Controls.Add(btnOnlStart, 0, 0);
            bar.Controls.Add(btnOnlPreviewXml, 1, 0);
            bar.Controls.Add(btnOnlCancel, 2, 0);
            bar.Controls.Add(lblOnlStatus, 3, 0);
            root.Controls.Add(bar, 0, 3);

            prgOnl = new ProgressBar { Dock = DockStyle.Top, Height = 12, Margin = new Padding(0, 0, 0, 6), Style = ProgressBarStyle.Blocks, Value = 0 };
            root.Controls.Add(prgOnl, 0, 4);

            txtOnlLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(24, 28, 34),
                ForeColor = Color.FromArgb(220, 232, 245),
                Font = new Font("Consolas", 8.5f)
            };
            root.Controls.Add(txtOnlLog, 0, 5);

            pnlTab4Online = root;
            pnlTab4Online.Visible = false;
            tabAction.Controls.Add(root);
            UpdateOnlineCacheStatus();
        }

        private CheckBox MakeOnlChk(string text, bool isChecked)
        {
            return new CheckBox { Text = text, Checked = isChecked, AutoSize = true, UseMnemonic = false, Margin = new Padding(4, 2, 8, 2) };
        }

        private void SetOnlinePresets(bool all, bool wepOnly)
        {
            chkOnlWord.Checked = all || wepOnly;
            chkOnlExcel.Checked = all || wepOnly;
            chkOnlPpt.Checked = all || wepOnly;
            chkOnlOutlook.Checked = all;
            chkOnlOneNote.Checked = all;
            chkOnlPublisher.Checked = all;
            chkOnlAccess.Checked = all;
            chkOnlVisio.Checked = all;
            chkOnlProject.Checked = all;
            chkOnlProofing.Checked = all;
            chkOnlTeams.Checked = all;
            chkOnlOneDrive.Checked = all;
        }

        private void UpdateOnlineCacheStatus()
        {
            if (lblOnlOfflineStatus == null || txtOnlFolder == null) return;
            if (OfficeCore.HasOfflineStreamFiles(txtOnlFolder.Text.Trim()))
            {
                lblOnlOfflineStatus.ForeColor = Color.FromArgb(16, 120, 60);
                lblOnlOfflineStatus.Text = "Offline: Ready";
            }
            else
            {
                lblOnlOfflineStatus.ForeColor = Color.FromArgb(110, 120, 132);
                lblOnlOfflineStatus.Text = "Offline: None";
            }
        }

        private M365OnlineOptions CollectOnlineOptions()
        {
            OnlineInstallerAction act = OnlineInstallerAction.Install;
            if (cmbOnlAction.SelectedIndex == 1) act = OnlineInstallerAction.DownloadSelectedArch;
            else if (cmbOnlAction.SelectedIndex == 2) act = OnlineInstallerAction.DownloadBoth;
            else if (cmbOnlAction.SelectedIndex == 3) act = OnlineInstallerAction.DeleteOffline;

            return new M365OnlineOptions
            {
                Word = chkOnlWord.Checked,
                Excel = chkOnlExcel.Checked,
                PowerPoint = chkOnlPpt.Checked,
                Outlook = chkOnlOutlook.Checked,
                OneNote = chkOnlOneNote.Checked,
                Publisher = chkOnlPublisher.Checked,
                Access = chkOnlAccess.Checked,
                Visio = chkOnlVisio.Checked,
                Project = chkOnlProject.Checked,
                ProofingTools = chkOnlProofing.Checked,
                Teams = chkOnlTeams.Checked,
                OneDrive = chkOnlOneDrive.Checked,
                Edition = rbOnl64.Checked ? "64" : "32",
                Action = act,
                OfflineFolder = txtOnlFolder.Text.Trim(),
                MatchOsLanguage = chkOnlMatchOs.Checked,
                MigrateAndShutdown = chkOnlMigrate.Checked,
                SetDefaultFileFormats = chkOnlFormats.Checked,
                DisableTelemetry = chkOnlTelemetry.Checked
            };
        }

        private void ShowXmlDialog(string title, string xml)
        {
            Form dlg = new Form
            {
                Text = title,
                Size = new Size(620, 460),
                StartPosition = FormStartPosition.CenterParent,
                MinimizeBox = false,
                MaximizeBox = false
            };
            TextBox tb = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill, Font = new Font("Consolas", 9.25f), Text = xml };
            Button btnClose = new Button { Text = "Close", Dock = DockStyle.Bottom, Height = 36 };
            btnClose.Click += (s, ev) => dlg.Close();
            dlg.Controls.Add(tb);
            dlg.Controls.Add(btnClose);
            dlg.ShowDialog(this);
        }

        private void SetOnlBusy(bool busy, string statusText, bool marquee)
        {
            if (InvokeRequired) { BeginInvoke(new Action(() => SetOnlBusy(busy, statusText, marquee))); return; }
            isOnlBusy = busy;
            btnOnlStart.Enabled = !busy;
            btnOnlPreviewXml.Enabled = !busy;
            btnOnlCancel.Enabled = busy;
            UpdateNavButtons();
            lblOnlStatus.Text = statusText;
            prgOnl.Style = marquee ? ProgressBarStyle.Marquee : ProgressBarStyle.Blocks;
            if (!marquee) prgOnl.Value = busy ? 0 : 100;
        }

        private void AppendOnlLog(string message)
        {
            if (InvokeRequired) { BeginInvoke(new Action(() => AppendOnlLog(message))); return; }
            txtOnlLog.AppendText(string.Format("[{0:HH:mm:ss}] {1}{2}", DateTime.Now, message, Environment.NewLine));
        }

        private async void BtnOnlStart_Click(object sender, EventArgs e)
        {
            M365OnlineOptions opt = CollectOnlineOptions();
            if (opt.Action != OnlineInstallerAction.DeleteOffline && !opt.HasAnySelected())
            {
                MessageBox.Show("Please select at least one app or product.", "Nothing Selected", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (opt.Action != OnlineInstallerAction.Install && string.IsNullOrWhiteSpace(opt.OfflineFolder))
            {
                MessageBox.Show("Please choose a valid Cache / Offline folder.", "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            txtOnlLog.Clear();
            onlCts = new CancellationTokenSource();
            CancellationToken token = onlCts.Token;

            if (opt.Action == OnlineInstallerAction.DeleteOffline)
            {
                string officeDir = Path.Combine(opt.OfflineFolder, "Office");
                if (!Directory.Exists(officeDir))
                {
                    AppendOnlLog("No offline Office folder found at: " + officeDir);
                    UpdateOnlineCacheStatus();
                    return;
                }
                if (MessageBox.Show("Delete offline files folder?\n\n" + officeDir, "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;

                SetOnlBusy(true, "Deleting offline files...", true);
                bool ok = await Task.Run(() => OfficeCore.SafeDeleteDirectory(officeDir, AppendOnlLog));
                UpdateOnlineCacheStatus();
                SetOnlBusy(false, ok ? "Deleted." : "Partial delete.", false);
                return;
            }

            string workDir = Path.Combine(Path.GetTempPath(), "PriexoOfficeCustomBuilder_M365Online_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
            SetOnlBusy(true, "Preparing engine...", true);
            try
            {
                Directory.CreateDirectory(workDir);
                string setupExe = Path.Combine(workDir, "setup.exe");
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.OdtResourceName, setupExe);
                AppendOnlLog("Extracted built-in Microsoft ODT setup.exe.");

                if (opt.Action == OnlineInstallerAction.DownloadSelectedArch || opt.Action == OnlineInstallerAction.DownloadBoth)
                {
                    Directory.CreateDirectory(opt.OfflineFolder);
                    string[] arches = (opt.Action == OnlineInstallerAction.DownloadBoth) ? new string[] { "32", "64" } : new string[] { opt.Edition };
                    foreach (string arch in arches)
                    {
                        string xmlPath = Path.Combine(workDir, "dl_" + arch + ".xml");
                        File.WriteAllText(xmlPath, OfficeCore.GenerateOnlineInstallerXml(opt, arch, true, opt.OfflineFolder));
                        AppendOnlLog("Downloading Microsoft 365 ProPlus (" + arch + "-bit) to: " + opt.OfflineFolder);
                        SetOnlBusy(true, "Downloading " + arch + "-bit...", true);
                        int dlCode = await Task.Run(() => OfficeCore.RunProcess(setupExe, "/download \"" + xmlPath + "\"", workDir, false, AppendOnlLog, token), token);
                        if (dlCode != 0) throw new InvalidOperationException("Download (" + arch + "-bit) failed with exit code " + dlCode);
                        AppendOnlLog("Completed " + arch + "-bit download.");
                    }
                    UpdateOnlineCacheStatus();
                    SetOnlBusy(false, "Download Ready!", false);
                    MessageBox.Show("Offline files downloaded successfully to:\n" + opt.OfflineFolder, "Download Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    bool useOffline = OfficeCore.HasOfflineStreamFiles(opt.OfflineFolder);
                    string src = useOffline ? opt.OfflineFolder : null;
                    string xmlPath = Path.Combine(workDir, "Office 365 Setup Config.xml");
                    File.WriteAllText(xmlPath, OfficeCore.GenerateOnlineInstallerXml(opt, opt.Edition, false, src));
                    AppendOnlLog("Mode: " + (useOffline ? "Offline Install from " + opt.OfflineFolder : "Online Install"));
                    AppendOnlLog("Architecture: " + opt.Edition + "-bit");

                    bool elevate = !IsRunningAsAdmin();
                    if (elevate) AppendOnlLog("Requesting Administrator permission (UAC)...");
                    SetOnlBusy(true, "Installing...", true);

                    int code = await Task.Run(() => OfficeCore.RunProcess(setupExe, "/configure \"" + xmlPath + "\"", workDir, elevate, AppendOnlLog, token), token);
                    AppendOnlLog("Installer exited with code: " + code);

                    if (code == 0 && opt.DisableTelemetry)
                    {
                        AppendOnlLog("Setting DisableTelemetry registry key...");
                        await Task.Run(() => OfficeCore.RunProcess("reg.exe", "add \"HKLM\\SOFTWARE\\Microsoft\\Office\\Common\\ClientTelemetry\" /v DisableTelemetry /t REG_DWORD /d 1 /f", workDir, elevate, AppendOnlLog, token), token);
                    }

                    if (code == 0)
                    {
                        SetOnlBusy(false, "Completed.", false);
                        MessageBox.Show("Microsoft 365 installation completed successfully!", "Done", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        SetOnlBusy(false, "Exited with code " + code, false);
                        prgOnl.Value = 0;
                        MessageBox.Show("Installer exited with code " + code + ". Check the log for details.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
            }
            catch (OperationCanceledException)
            {
                AppendOnlLog("Operation cancelled by user.");
                SetOnlBusy(false, "Cancelled.", false);
                prgOnl.Value = 0;
            }
            catch (Exception ex)
            {
                AppendOnlLog("ERROR: " + ex.Message);
                SetOnlBusy(false, "Failed.", false);
                prgOnl.Value = 0;
                MessageBox.Show("Operation failed:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                OfficeCore.SafeDeleteDirectory(workDir, null);
                UpdateOnlineCacheStatus();
            }
        }

        // Helpers for automated UI testing
        public int TabCount { get { return tabs.TabCount; } }
        public bool IsInstallSelected { get { return rbModeInstall.Checked; } }
        public bool IsCustomSelected { get { return rbModeCustom.Checked; } }
        public bool IsOnlineSelected { get { return rbModeOnline.Checked; } }
        public void SelectTab(int idx) { tabs.SelectedIndex = idx; }
    }
}
