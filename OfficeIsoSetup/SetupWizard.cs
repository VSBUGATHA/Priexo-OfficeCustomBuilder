using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;

namespace OfficeIsoSetup
{
    public class AppEntry
    {
        public string Id { get; set; }
        public string DisplayName { get; set; }
        public bool Selected { get; set; }

        public AppEntry(string id, string displayName, bool selected)
        {
            Id = id;
            DisplayName = displayName;
            Selected = selected;
        }
    }

    public class SetupProfile
    {
        public string ProductDisplayName { get; set; }
        public string ProductId { get; set; }
        public string Edition { get; set; }
        public string Channel { get; set; }
        public string LanguageCode { get; set; }
        public string Version { get; set; }
        public List<AppEntry> Apps { get; set; }

        public SetupProfile()
        {
            ProductDisplayName = "Microsoft 365 Apps for Enterprise";
            ProductId = "O365ProPlusRetail";
            Edition = "64";
            Channel = "Current";
            LanguageCode = "en-us";
            Version = string.Empty;
            Apps = CreateAllApps(new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Access", "Excel", "PowerPoint", "Word" });
        }

        public static List<AppEntry> CreateAllApps(HashSet<string> defaultSelected)
        {
            return new List<AppEntry>
            {
                new AppEntry("Access", "Microsoft Access", defaultSelected.Contains("Access")),
                new AppEntry("Excel", "Microsoft Excel", defaultSelected.Contains("Excel")),
                new AppEntry("PowerPoint", "Microsoft PowerPoint", defaultSelected.Contains("PowerPoint")),
                new AppEntry("Word", "Microsoft Word", defaultSelected.Contains("Word")),
                new AppEntry("OneDrive", "Microsoft OneDrive", defaultSelected.Contains("OneDrive")),
                new AppEntry("Groove", "Microsoft OneDrive for Business (Groove)", defaultSelected.Contains("Groove")),
                new AppEntry("OneNote", "Microsoft OneNote", defaultSelected.Contains("OneNote")),
                new AppEntry("Outlook", "Microsoft Outlook (Classic)", defaultSelected.Contains("Outlook")),
                new AppEntry("OutlookForWindows", "Microsoft Outlook (New)", defaultSelected.Contains("OutlookForWindows")),
                new AppEntry("Publisher", "Microsoft Publisher", defaultSelected.Contains("Publisher")),
                new AppEntry("Teams", "Microsoft Teams", defaultSelected.Contains("Teams")),
                new AppEntry("Lync", "Skype for Business (Lync)", defaultSelected.Contains("Lync"))
            };
        }

        public static SetupProfile Load(string rootDir)
        {
            SetupProfile profile = new SetupProfile();
            string iniPath = Path.Combine(rootDir, "product.ini");
            if (File.Exists(iniPath))
            {
                HashSet<string> defApps = null;
                foreach (string rawLine in File.ReadAllLines(iniPath))
                {
                    string line = rawLine.Trim();
                    if (line.Length == 0 || line.StartsWith("#") || line.StartsWith(";") || line.StartsWith("[")) continue;
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1).Trim();
                    if (key.Equals("ProductName", StringComparison.OrdinalIgnoreCase) && val.Length > 0) profile.ProductDisplayName = val;
                    else if (key.Equals("ProductId", StringComparison.OrdinalIgnoreCase) && val.Length > 0) profile.ProductId = val;
                    else if (key.Equals("Edition", StringComparison.OrdinalIgnoreCase) && val.Length > 0) profile.Edition = val;
                    else if (key.Equals("Channel", StringComparison.OrdinalIgnoreCase) && val.Length > 0) profile.Channel = val;
                    else if (key.Equals("Language", StringComparison.OrdinalIgnoreCase) && val.Length > 0) profile.LanguageCode = val;
                    else if (key.Equals("Version", StringComparison.OrdinalIgnoreCase) && val.Length > 0) profile.Version = val;
                    else if (key.Equals("DefaultApps", StringComparison.OrdinalIgnoreCase) && val.Length > 0)
                    {
                        defApps = new HashSet<string>(
                            val.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries).Select(s => s.Trim()),
                            StringComparer.OrdinalIgnoreCase);
                    }
                }
                if (defApps != null && defApps.Count > 0)
                {
                    profile.Apps = CreateAllApps(defApps);
                }
            }

            if (string.IsNullOrWhiteSpace(profile.Version))
            {
                profile.Version = DetectVersion(rootDir);
            }
            return profile;
        }

        public static string DetectVersion(string rootDir)
        {
            string dataDir = Path.Combine(rootDir, "Office", "Data");
            if (!Directory.Exists(dataDir)) return string.Empty;
            foreach (string dir in Directory.GetDirectories(dataDir))
            {
                string name = Path.GetFileName(dir);
                if (Regex.IsMatch(name, @"^\d+\.\d+\.\d+\.\d+$")) return name;
            }
            foreach (string file in Directory.GetFiles(dataDir, "v*_*.cab"))
            {
                Match m = Regex.Match(Path.GetFileNameWithoutExtension(file), @"(\d+\.\d+\.\d+\.\d+)");
                if (m.Success) return m.Groups[1].Value;
            }
            return string.Empty;
        }

        public string GenerateXml(string sourcePath)
        {
            StringBuilder sb = new StringBuilder();
            XmlWriterSettings settings = new XmlWriterSettings
            {
                Indent = true,
                IndentChars = "  ",
                OmitXmlDeclaration = true
            };
            using (XmlWriter w = XmlWriter.Create(sb, settings))
            {
                w.WriteStartElement("Configuration");
                w.WriteStartElement("Add");
                if (!string.IsNullOrWhiteSpace(sourcePath))
                {
                    w.WriteAttributeString("SourcePath", sourcePath);
                }
                w.WriteAttributeString("OfficeClientEdition", Edition);
                w.WriteAttributeString("Channel", Channel);
                if (!string.IsNullOrWhiteSpace(Version))
                {
                    w.WriteAttributeString("Version", Version);
                }
                w.WriteStartElement("Product");
                w.WriteAttributeString("ID", ProductId);
                foreach (string lang in LanguageCode.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", lang.Trim().ToLowerInvariant());
                    w.WriteEndElement();
                }
                foreach (AppEntry app in Apps.Where(a => !a.Selected))
                {
                    w.WriteStartElement("ExcludeApp");
                    w.WriteAttributeString("ID", app.Id);
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteStartElement("Updates");
                w.WriteAttributeString("Enabled", "TRUE");
                w.WriteEndElement();
                w.WriteStartElement("Display");
                w.WriteAttributeString("Level", "Full");
                w.WriteAttributeString("AcceptEULA", "TRUE");
                w.WriteEndElement();
                w.WriteEndElement();
            }
            return sb.ToString() + Environment.NewLine;
        }
    }

    public static class IconFactory
    {
        public static Bitmap CreateDriveIcon(int size)
        {
            Bitmap bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                Rectangle body = new Rectangle(1, size / 2 - 4, size - 3, size / 2);
                using (LinearGradientBrush br = new LinearGradientBrush(body, Color.FromArgb(235, 240, 246), Color.FromArgb(170, 180, 195), 90f))
                {
                    g.FillRectangle(br, body);
                }
                using (Pen p = new Pen(Color.FromArgb(95, 108, 125), 1f))
                {
                    g.DrawRectangle(p, body);
                }
                Point[] top = new Point[]
                {
                    new Point(1, size / 2 - 4),
                    new Point(4, size / 2 - 7),
                    new Point(size - 5, size / 2 - 7),
                    new Point(size - 2, size / 2 - 4)
                };
                using (SolidBrush brTop = new SolidBrush(Color.FromArgb(220, 226, 234)))
                {
                    g.FillPolygon(brTop, top);
                }
                using (Pen p = new Pen(Color.FromArgb(110, 122, 138), 1f))
                {
                    g.DrawPolygon(p, top);
                }
                using (SolidBrush dark = new SolidBrush(Color.FromArgb(80, 90, 105)))
                {
                    g.FillRectangle(dark, 4, size / 2 - 1, size - 11, 2);
                }
                using (SolidBrush led = new SolidBrush(Color.FromArgb(46, 170, 72)))
                {
                    g.FillRectangle(led, size - 6, size / 2 - 1, 2, 2);
                }
            }
            return bmp;
        }

        public static Bitmap CreateRedXIcon(int size)
        {
            Bitmap bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                int pad = Math.Max(3, size / 5);
                using (Pen pOuter = new Pen(Color.FromArgb(140, 20, 20), 4.2f))
                {
                    pOuter.StartCap = LineCap.Round;
                    pOuter.EndCap = LineCap.Round;
                    g.DrawLine(pOuter, pad, pad, size - pad - 1, size - pad - 1);
                    g.DrawLine(pOuter, size - pad - 1, pad, pad, size - pad - 1);
                }
                using (Pen pInner = new Pen(Color.FromArgb(215, 38, 38), 2.4f))
                {
                    pInner.StartCap = LineCap.Round;
                    pInner.EndCap = LineCap.Round;
                    g.DrawLine(pInner, pad, pad, size - pad - 1, size - pad - 1);
                    g.DrawLine(pInner, size - pad - 1, pad, pad, size - pad - 1);
                }
            }
            return bmp;
        }

        public static Bitmap CreateDiscToolsIcon(int size)
        {
            Bitmap bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                Rectangle disc = new Rectangle(2, 2, size - 10, size - 10);
                using (LinearGradientBrush br = new LinearGradientBrush(disc, Color.FromArgb(228, 232, 240), Color.FromArgb(170, 175, 198), 45f))
                {
                    g.FillEllipse(br, disc);
                }
                using (Pen p = new Pen(Color.FromArgb(115, 120, 140), 1.4f))
                {
                    g.DrawEllipse(p, disc);
                }
                using (SolidBrush sheen = new SolidBrush(Color.FromArgb(95, 220, 190, 240)))
                {
                    g.FillPie(sheen, disc, 20, 50);
                    g.FillPie(sheen, disc, 200, 50);
                }
                int hole = size / 4;
                Rectangle inner = new Rectangle(disc.X + (disc.Width - hole) / 2, disc.Y + (disc.Height - hole) / 2, hole, hole);
                g.FillEllipse(Brushes.White, inner);
                using (Pen p = new Pen(Color.FromArgb(120, 125, 145), 1.2f))
                {
                    g.DrawEllipse(p, inner);
                }
                using (Pen pBlue = new Pen(Color.FromArgb(40, 100, 175), 4.2f))
                {
                    pBlue.StartCap = LineCap.Round;
                    pBlue.EndCap = LineCap.Round;
                    g.DrawLine(pBlue, size - 20, size - 20, size - 5, size - 5);
                }
                using (Pen pGray = new Pen(Color.FromArgb(110, 118, 128), 3.4f))
                {
                    pGray.StartCap = LineCap.Round;
                    pGray.EndCap = LineCap.Round;
                    g.DrawLine(pGray, size - 5, size - 20, size - 20, size - 5);
                }
            }
            return bmp;
        }
    }

    public class SetupForm : Form
    {
        private readonly string rootDir;
        private readonly SetupProfile profile;

        private Panel pnlChoice;
        private Panel pnlCustomize;
        private Panel pnlTreeHost;
        private Label lblCustomizeSummary;

        private readonly Bitmap bmpDrive;
        private readonly Bitmap bmpRedX;
        private readonly Bitmap bmpDisc;

        private readonly Dictionary<string, Button> appDropButtons = new Dictionary<string, Button>();
        private readonly Dictionary<string, Label> appLabels = new Dictionary<string, Label>();

        public SetupForm()
        {
            rootDir = AppDomain.CurrentDomain.BaseDirectory;
            profile = SetupProfile.Load(rootDir);

            bmpDrive = IconFactory.CreateDriveIcon(18);
            bmpRedX = IconFactory.CreateRedXIcon(18);
            bmpDisc = IconFactory.CreateDiscToolsIcon(44);

            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            Text = profile.ProductDisplayName + " Setup";
            ClientSize = new Size(650, 490);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            Icon = SystemIcons.Application;
            DoubleBuffered = true;

            BuildChoicePanel();
            BuildCustomizePanel();

            Controls.Add(pnlChoice);
            Controls.Add(pnlCustomize);
            ShowPage(false);
        }

        private void DrawGoldWaveBanner(Graphics g, int w, int h)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath path = new GraphicsPath())
            {
                path.AddLine(0, h - 78, 0, h);
                path.AddLine(0, h, w, h);
                path.AddLine(w, h, w, h - 54);
                path.AddBezier(
                    new Point(w, h - 54),
                    new Point((int)(w * 0.65), h - 10),
                    new Point((int)(w * 0.30), h - 30),
                    new Point(0, h - 78));
                path.CloseFigure();
                using (LinearGradientBrush br = new LinearGradientBrush(
                    new Rectangle(0, h - 90, w, 95),
                    Color.FromArgb(255, 212, 74),
                    Color.FromArgb(255, 190, 24),
                    15f))
                {
                    g.FillPath(br, path);
                }
            }
            using (GraphicsPath gloss = new GraphicsPath())
            {
                gloss.AddLine(0, h - 56, 0, h);
                gloss.AddLine(0, h, w, h);
                gloss.AddLine(w, h, w, h - 36);
                gloss.AddBezier(
                    new Point(w, h - 36),
                    new Point((int)(w * 0.60), h + 4),
                    new Point((int)(w * 0.25), h - 22),
                    new Point(0, h - 56));
                gloss.CloseFigure();
                using (SolidBrush br2 = new SolidBrush(Color.FromArgb(120, 255, 232, 128)))
                {
                    g.FillPath(br2, gloss);
                }
            }
        }

        private void BuildChoicePanel()
        {
            pnlChoice = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
            pnlChoice.Paint += (s, e) => DrawGoldWaveBanner(e.Graphics, pnlChoice.Width, pnlChoice.Height);

            PictureBox pic = new PictureBox
            {
                Image = bmpDisc,
                SizeMode = PictureBoxSizeMode.AutoSize,
                Location = new Point(22, 18),
                BackColor = Color.Transparent
            };

            Label lblTitle = new Label
            {
                Text = "Choose the installation you want",
                Font = new Font("Segoe UI", 16.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(30, 35, 42),
                AutoSize = true,
                Location = new Point(78, 22),
                BackColor = Color.Transparent
            };

            string verText = string.IsNullOrEmpty(profile.Version) ? "" : (" (v" + profile.Version + ")");
            Label lblSubtitle = new Label
            {
                Text = "Please choose your preferred type of " + profile.ProductDisplayName + verText + "\ninstallation below.",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(55, 60, 68),
                AutoSize = true,
                Location = new Point(80, 74),
                BackColor = Color.Transparent
            };

            string defList = string.Join(", ", profile.Apps.Where(a => a.Selected).Select(a => a.DisplayName.Replace("Microsoft ", "")));
            Label lblDefaultHint = new Label
            {
                Text = "Default (Install Now): " + defList,
                Font = new Font("Segoe UI", 8.75f, FontStyle.Italic),
                ForeColor = Color.FromArgb(100, 108, 118),
                AutoSize = true,
                Location = new Point(80, 118),
                BackColor = Color.Transparent
            };

            Button btnInstallNow = new Button
            {
                Text = "&Install Now",
                Font = new Font("Segoe UI", 12f, FontStyle.Regular),
                Size = new Size(196, 54),
                Location = new Point(227, 178),
                UseVisualStyleBackColor = true,
                Cursor = Cursors.Hand
            };
            btnInstallNow.Click += (s, e) => StartInstallation();

            Button btnCustomize = new Button
            {
                Text = "&Customize",
                Font = new Font("Segoe UI", 11.25f, FontStyle.Regular),
                Size = new Size(154, 46),
                Location = new Point(248, 260),
                UseVisualStyleBackColor = true,
                Cursor = Cursors.Hand
            };
            btnCustomize.Click += (s, e) => ShowPage(true);

            Label lblFoot = new Label
            {
                Text = string.Format("{0}-bit • {1} • Self-contained Offline Installer", profile.Edition, profile.LanguageCode),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(75, 62, 18),
                AutoSize = true,
                Anchor = AnchorStyles.Left | AnchorStyles.Bottom,
                Location = new Point(16, 462),
                BackColor = Color.Transparent
            };

            pnlChoice.Controls.AddRange(new Control[] { pic, lblTitle, lblSubtitle, lblDefaultHint, btnInstallNow, btnCustomize, lblFoot });
        }

        private void BuildCustomizePanel()
        {
            pnlCustomize = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Visible = false };

            PictureBox pic = new PictureBox
            {
                Image = bmpDisc,
                Size = new Size(34, 34),
                SizeMode = PictureBoxSizeMode.Zoom,
                Location = new Point(18, 12)
            };

            Label lblTitle = new Label
            {
                Text = "Installation Options",
                Font = new Font("Segoe UI", 14.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(30, 35, 42),
                AutoSize = true,
                Location = new Point(58, 12)
            };

            Label lblSub = new Label
            {
                Text = "Click any app's icon dropdown to choose 'Run from My Computer' or 'Not Available' (X).",
                Font = new Font("Segoe UI", 8.75f, FontStyle.Regular),
                ForeColor = Color.FromArgb(85, 92, 102),
                AutoSize = true,
                Location = new Point(60, 42)
            };

            pnlTreeHost = new Panel
            {
                Location = new Point(22, 68),
                Size = new Size(606, 330),
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                AutoScroll = true
            };
            BuildTreeRows();

            lblCustomizeSummary = new Label
            {
                Location = new Point(22, 406),
                Size = new Size(606, 24),
                Font = new Font("Segoe UI", 8.75f, FontStyle.Regular),
                ForeColor = Color.FromArgb(55, 65, 78)
            };

            Panel bottomBar = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 52,
                BackColor = Color.FromArgb(245, 246, 248)
            };
            bottomBar.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 1, BackColor = Color.FromArgb(215, 220, 228) });

            Button btnBack = new Button { Text = "← Back", Size = new Size(92, 32), Location = new Point(22, 10), UseVisualStyleBackColor = true };
            btnBack.Click += (s, e) => ShowPage(false);

            Button btnPreset = new Button { Text = "Word + Excel + PPT + Access", Size = new Size(200, 32), Location = new Point(122, 10), UseVisualStyleBackColor = true };
            btnPreset.Click += (s, e) =>
            {
                foreach (AppEntry app in profile.Apps)
                {
                    app.Selected = (app.Id == "Word" || app.Id == "Excel" || app.Id == "PowerPoint" || app.Id == "Access");
                }
                RefreshTreeVisuals();
            };

            Button btnInstallCustom = new Button
            {
                Text = "&Install Now",
                Size = new Size(124, 32),
                Location = new Point(406, 10),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(0, 120, 212),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnInstallCustom.FlatAppearance.BorderSize = 0;
            btnInstallCustom.Click += (s, e) => StartInstallation();

            Button btnClose = new Button { Text = "Close", Size = new Size(88, 32), Location = new Point(538, 10), UseVisualStyleBackColor = true };
            btnClose.Click += (s, e) => Close();

            bottomBar.Controls.AddRange(new Control[] { btnBack, btnPreset, btnInstallCustom, btnClose });
            pnlCustomize.Controls.AddRange(new Control[] { pic, lblTitle, lblSub, pnlTreeHost, lblCustomizeSummary, bottomBar });
            RefreshTreeVisuals();
        }

        private void BuildTreeRows()
        {
            pnlTreeHost.Controls.Clear();
            appDropButtons.Clear();
            appLabels.Clear();

            Panel rootRow = new Panel { Location = new Point(0, 2), Size = new Size(582, 26), BackColor = Color.White };
            Label lblMinus = new Label
            {
                Text = "−",
                Font = new Font("Consolas", 8.5f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter,
                BorderStyle = BorderStyle.FixedSingle,
                Size = new Size(13, 13),
                Location = new Point(8, 6),
                ForeColor = Color.FromArgb(70, 75, 82)
            };
            PictureBox picRootIcon = new PictureBox { Image = bmpDrive, Size = new Size(18, 18), SizeMode = PictureBoxSizeMode.CenterImage, Location = new Point(26, 4) };
            Label lblRootState = new Label
            {
                Text = "Microsoft Office (" + profile.ProductDisplayName + ")",
                Font = new Font("Segoe UI", 9.25f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(50, 4),
                Cursor = Cursors.Hand
            };
            Button btnRootMenu = new Button { Text = "▾", Size = new Size(22, 22), Location = new Point(550, 2), FlatStyle = FlatStyle.Popup, Font = new Font("Segoe UI", 8f) };
            btnRootMenu.Click += (s, e) => ShowRootMenu(btnRootMenu);
            lblRootState.Click += (s, e) => ShowRootMenu(lblRootState);
            rootRow.Controls.AddRange(new Control[] { lblMinus, picRootIcon, lblRootState, btnRootMenu });
            pnlTreeHost.Controls.Add(rootRow);

            pnlTreeHost.Paint += (s, e) =>
            {
                int oy = pnlTreeHost.AutoScrollPosition.Y;
                using (Pen dotted = new Pen(Color.FromArgb(165, 170, 178), 1f))
                {
                    dotted.DashStyle = DashStyle.Dot;
                    int lastY = oy + 30 + (profile.Apps.Count - 1) * 24 + 12;
                    e.Graphics.DrawLine(dotted, 14, oy + 22, 14, lastY);
                    for (int i = 0; i < profile.Apps.Count; i++)
                    {
                        int y = oy + 30 + i * 24 + 12;
                        e.Graphics.DrawLine(dotted, 14, y, 30, y);
                    }
                }
            };

            int yPos = 30;
            foreach (AppEntry app in profile.Apps)
            {
                AppEntry captured = app;
                Button btnDrop = new Button
                {
                    Location = new Point(30, yPos),
                    Size = new Size(46, 22),
                    FlatStyle = FlatStyle.Flat,
                    BackColor = Color.FromArgb(245, 246, 248),
                    ImageAlign = ContentAlignment.MiddleLeft,
                    Text = "▾",
                    TextAlign = ContentAlignment.MiddleRight,
                    Font = new Font("Segoe UI", 8f),
                    Padding = new Padding(3, 0, 3, 0),
                    Cursor = Cursors.Hand
                };
                btnDrop.FlatAppearance.BorderColor = Color.FromArgb(190, 196, 205);
                btnDrop.Click += (s, e) => ShowAppMenu(captured, btnDrop);

                Label lblApp = new Label { Text = app.DisplayName, Location = new Point(82, yPos + 3), AutoSize = true, Cursor = Cursors.Hand };
                lblApp.Click += (s, e) => ShowAppMenu(captured, btnDrop);

                pnlTreeHost.Controls.Add(btnDrop);
                pnlTreeHost.Controls.Add(lblApp);
                appDropButtons[app.Id] = btnDrop;
                appLabels[app.Id] = lblApp;
                yPos += 24;
            }
        }

        private void ShowRootMenu(Control anchor)
        {
            ContextMenuStrip menu = new ContextMenuStrip();
            ToolStripMenuItem miAll = new ToolStripMenuItem("Run all from My Computer", bmpDrive);
            miAll.Click += (s, e) => { foreach (AppEntry a in profile.Apps) a.Selected = true; RefreshTreeVisuals(); };
            ToolStripMenuItem miNone = new ToolStripMenuItem("Not Available (Uncheck all)", bmpRedX);
            miNone.Click += (s, e) => { foreach (AppEntry a in profile.Apps) a.Selected = false; RefreshTreeVisuals(); };
            menu.Items.Add(miAll);
            menu.Items.Add(miNone);
            menu.Show(anchor, new Point(0, anchor.Height));
        }

        private void ShowAppMenu(AppEntry app, Control anchor)
        {
            ContextMenuStrip menu = new ContextMenuStrip();
            ToolStripMenuItem miRun = new ToolStripMenuItem("Run from My Computer", bmpDrive) { Checked = app.Selected };
            miRun.Font = new Font("Segoe UI", 9f, app.Selected ? FontStyle.Bold : FontStyle.Regular);
            miRun.Click += (s, e) => { app.Selected = true; RefreshTreeVisuals(); };
            ToolStripMenuItem miExclude = new ToolStripMenuItem("Not Available", bmpRedX) { Checked = !app.Selected };
            miExclude.Font = new Font("Segoe UI", 9f, !app.Selected ? FontStyle.Bold : FontStyle.Regular);
            miExclude.Click += (s, e) => { app.Selected = false; RefreshTreeVisuals(); };
            menu.Items.Add(miRun);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(miExclude);
            menu.Show(anchor, new Point(0, anchor.Height));
        }

        private void RefreshTreeVisuals()
        {
            foreach (AppEntry app in profile.Apps)
            {
                Button btn;
                Label lbl;
                if (appDropButtons.TryGetValue(app.Id, out btn))
                {
                    btn.Image = app.Selected ? bmpDrive : bmpRedX;
                    btn.BackColor = app.Selected ? Color.FromArgb(245, 248, 252) : Color.FromArgb(254, 245, 245);
                }
                if (appLabels.TryGetValue(app.Id, out lbl))
                {
                    lbl.Font = new Font("Segoe UI", 9.25f, app.Selected ? FontStyle.Regular : FontStyle.Bold);
                    lbl.ForeColor = app.Selected ? Color.FromArgb(25, 30, 38) : Color.FromArgb(75, 80, 88);
                }
            }

            List<string> selected = profile.Apps.Where(a => a.Selected).Select(a => a.DisplayName.Replace("Microsoft ", "")).ToList();
            if (selected.Count == 0)
            {
                lblCustomizeSummary.ForeColor = Color.FromArgb(180, 35, 35);
                lblCustomizeSummary.Text = "Please select at least 1 application ('Run from My Computer') before installing.";
            }
            else
            {
                lblCustomizeSummary.ForeColor = Color.FromArgb(40, 52, 65);
                lblCustomizeSummary.Text = string.Format("Installing ({0}/{1}): {2}", selected.Count, profile.Apps.Count, string.Join(", ", selected));
            }
        }

        private void ShowPage(bool customize)
        {
            pnlChoice.Visible = !customize;
            pnlCustomize.Visible = customize;
            if (customize) RefreshTreeVisuals();
        }

        private bool IsRunningAsAdmin()
        {
            try { return new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator); }
            catch { return false; }
        }

        private void StartInstallation()
        {
            if (!profile.Apps.Any(a => a.Selected))
            {
                MessageBox.Show("Please choose at least one application ('Run from My Computer') to install.",
                    "No Applications Selected", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string setupOdt = Path.Combine(rootDir, "files", "setup.exe");
            if (!File.Exists(setupOdt))
            {
                MessageBox.Show("Could not find files\\setup.exe in:\n" + rootDir,
                    "Missing Installer Engine", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                string tempXml = Path.Combine(Path.GetTempPath(), "OfficeIsoSetup_Config.xml");
                File.WriteAllText(tempXml, profile.GenerateXml(rootDir));

                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = setupOdt,
                    Arguments = "/configure \"" + tempXml + "\"",
                    WorkingDirectory = rootDir,
                    UseShellExecute = true
                };
                if (!IsRunningAsAdmin()) psi.Verb = "runas";

                Process.Start(psi);
                Close();
            }
            catch (System.ComponentModel.Win32Exception ex)
            {
                if (ex.NativeErrorCode != 1223)
                {
                    MessageBox.Show("Could not start installation:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not start installation:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            if (args != null && args.Length > 0 && args[0] == "--selftest")
            {
                string logPath = args.Length > 1 ? args[1] : Path.Combine(Path.GetTempPath(), "setup_selftest.log");
                SetupProfile p = SetupProfile.Load(AppDomain.CurrentDomain.BaseDirectory);
                string[] lines = new string[]
                {
                    "PRODUCT=" + p.ProductDisplayName + " (" + p.ProductId + ")",
                    "VERSION=" + p.Version,
                    "DEFAULT_INCLUDED=" + string.Join(",", p.Apps.Where(a => a.Selected).Select(a => a.Id)),
                    "--- XML ---",
                    p.GenerateXml(AppDomain.CurrentDomain.BaseDirectory).Trim()
                };
                File.WriteAllLines(logPath, lines);
                return 0;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm());
            return 0;
        }
    }
}
