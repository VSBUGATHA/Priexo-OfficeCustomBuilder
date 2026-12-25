using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace OfficeCustomBuilder
{
    public enum BuilderMode
    {
        Install,
        CustomIso,
        M365Online
    }

    public class OfficeProduct
    {
        public string DisplayName { get; set; }
        public string ProductId { get; set; }
        public string DefaultChannel { get; set; }
        public string ShortLabel { get; set; }

        public OfficeProduct(string displayName, string productId, string defaultChannel, string shortLabel)
        {
            DisplayName = displayName;
            ProductId = productId;
            DefaultChannel = defaultChannel;
            ShortLabel = shortLabel;
        }

        public override string ToString()
        {
            return DisplayName;
        }
    }

    public class OfficeAppItem
    {
        public string Id { get; set; }
        public string DisplayName { get; set; }
        public string Description { get; set; }
        public bool DefaultChecked { get; set; }

        public OfficeAppItem(string id, string displayName, string description, bool defaultChecked)
        {
            Id = id;
            DisplayName = displayName;
            Description = description;
            DefaultChecked = defaultChecked;
        }
    }

    public class LanguageOption
    {
        public string DisplayName { get; set; }
        public string Code { get; set; }

        public LanguageOption(string displayName, string code)
        {
            DisplayName = displayName;
            Code = code;
        }

        public override string ToString()
        {
            return DisplayName;
        }
    }

    public class BuildOptions
    {
        public BuilderMode Mode { get; set; }
        public OfficeProduct Product { get; set; }
        public string Edition { get; set; } // "64" or "32"
        public string Channel { get; set; }
        public string LanguageCode { get; set; }
        public List<string> IncludedApps { get; set; }
        public List<string> ExcludedApps { get; set; }

        // Install options
        public bool AcceptEula { get; set; }
        public bool ShowInstallerUi { get; set; }
        public bool DownloadFirst { get; set; }

        // ISO options
        public string OutputIsoPath { get; set; }
        public string VolumeLabel { get; set; }
        public bool CleanupStaging { get; set; }
        public bool VerifyIsoAfterBuild { get; set; }
        public bool OpenFolderWhenDone { get; set; }

        public BuildOptions()
        {
            IncludedApps = new List<string>();
            ExcludedApps = new List<string>();
        }
    }

    public static class OfficeCatalog
    {
        public static readonly List<OfficeProduct> Products = new List<OfficeProduct>
        {
            new OfficeProduct("Microsoft 365 Apps for Enterprise", "O365ProPlusRetail", "Current", "M365"),
            new OfficeProduct("Microsoft 365 Apps for Business", "O365BusinessRetail", "Current", "M365B"),
            new OfficeProduct("Office LTSC 2024 Professional Plus (Volume)", "ProPlus2024Volume", "PerpetualVL2024", "O2024Pro"),
            new OfficeProduct("Office LTSC 2024 Standard (Volume)", "Standard2024Volume", "PerpetualVL2024", "O2024Std"),
            new OfficeProduct("Office 2024 Home & Business (Retail)", "HomeBusiness2024Retail", "Current", "O2024HB"),
            new OfficeProduct("Office 2024 Home (Retail)", "Home2024Retail", "Current", "O2024Home"),
            new OfficeProduct("Office LTSC 2021 Professional Plus (Volume)", "ProPlus2021Volume", "PerpetualVL2021", "O2021Pro"),
            new OfficeProduct("Office LTSC 2021 Standard (Volume)", "Standard2021Volume", "PerpetualVL2021", "O2021Std"),
            new OfficeProduct("Office 2021 Home & Business (Retail)", "HomeBusiness2021Retail", "Current", "O2021HB"),
            new OfficeProduct("Office 2019 Professional Plus (Volume)", "ProPlus2019Volume", "PerpetualVL2019", "O2019Pro")
        };

        public static readonly List<string> Channels = new List<string>
        {
            "Current",
            "MonthlyEnterprise",
            "SemiAnnual",
            "PerpetualVL2024",
            "PerpetualVL2021",
            "PerpetualVL2019"
        };

        public static readonly List<LanguageOption> Languages = new List<LanguageOption>
        {
            new LanguageOption("English (US) - en-us", "en-us"),
            new LanguageOption("English (UK) - en-gb", "en-gb"),
            new LanguageOption("English (US) + Telugu - en-us,te-in", "en-us,te-in"),
            new LanguageOption("Telugu - te-in", "te-in"),
            new LanguageOption("Hindi - hi-in", "hi-in"),
            new LanguageOption("English (US) + Hindi - en-us,hi-in", "en-us,hi-in")
        };

        public static readonly List<OfficeAppItem> Apps = new List<OfficeAppItem>
        {
            new OfficeAppItem("Word", "Word", "Document editor", true),
            new OfficeAppItem("Excel", "Excel", "Spreadsheets", true),
            new OfficeAppItem("PowerPoint", "PowerPoint", "Presentations", true),
            new OfficeAppItem("Access", "Access", "Database app", true),
            new OfficeAppItem("Outlook", "Outlook (Classic)", "Email & calendar", false),
            new OfficeAppItem("OutlookForWindows", "Outlook (New)", "Modern Outlook app", false),
            new OfficeAppItem("OneNote", "OneNote", "Note-taking", false),
            new OfficeAppItem("Publisher", "Publisher", "Desktop publishing", false),
            new OfficeAppItem("Teams", "Microsoft Teams", "Chat & meetings", false),
            new OfficeAppItem("OneDrive", "OneDrive (Desktop)", "Cloud sync client", false),
            new OfficeAppItem("Groove", "OneDrive for Business (Groove)", "Legacy sync client", false),
            new OfficeAppItem("Lync", "Skype for Business (Lync)", "Legacy messaging", false)
        };

        public static string SuggestVolumeLabel(OfficeProduct product, List<string> includedApps, string edition)
        {
            StringBuilder initials = new StringBuilder();
            if (includedApps.Count == Apps.Count)
            {
                initials.Append("FULL");
            }
            else if (includedApps.Count <= 4)
            {
                foreach (string app in includedApps)
                {
                    if (!string.IsNullOrEmpty(app))
                    {
                        initials.Append(char.ToUpperInvariant(app[0]));
                    }
                }
            }
            else
            {
                initials.Append("CUSTOM");
            }

            string raw = string.Format("{0}_{1}_x{2}", product.ShortLabel, initials.ToString(), edition);
            raw = Regex.Replace(raw, @"[^A-Za-z0-9_]", "");
            if (raw.Length > 30)
            {
                raw = raw.Substring(0, 30);
            }
            return raw;
        }
    }

    public static class EmbeddedEngine
    {
        public const string OdtResourceName = "odt_setup.exe.gz";
        public const string WizardResourceName = "iso_wizard.exe.gz";

        public static bool HasEmbeddedResources()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] names = asm.GetManifestResourceNames();
            return names.Contains(OdtResourceName) && names.Contains(WizardResourceName);
        }

        public static void ExtractResourceGzip(string resourceName, string outputPath)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream resStream = asm.GetManifestResourceStream(resourceName))
            {
                if (resStream == null)
                {
                    throw new InvalidOperationException("Embedded resource missing: " + resourceName);
                }
                string dir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                using (GZipStream gz = new GZipStream(resStream, CompressionMode.Decompress))
                using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    gz.CopyTo(fs);
                }
            }
        }
    }

    public enum OnlineInstallerAction
    {
        Install,
        DownloadBoth,
        DownloadSelectedArch,
        DeleteOffline
    }

    public class M365OnlineOptions
    {
        public bool Word { get; set; }
        public bool Excel { get; set; }
        public bool PowerPoint { get; set; }
        public bool Outlook { get; set; }
        public bool OneNote { get; set; }
        public bool Publisher { get; set; }
        public bool Access { get; set; }
        public bool Visio { get; set; }
        public bool Project { get; set; }
        public bool ProofingTools { get; set; }
        public bool Teams { get; set; }
        public bool OneDrive { get; set; }

        public string Edition { get; set; } // "64" or "32"
        public OnlineInstallerAction Action { get; set; }
        public string OfflineFolder { get; set; }
        public bool MatchOsLanguage { get; set; }
        public bool MigrateAndShutdown { get; set; }
        public bool SetDefaultFileFormats { get; set; }
        public bool DisableTelemetry { get; set; }

        public bool HasAnySelected()
        {
            return Word || Excel || PowerPoint || Outlook || OneNote || Publisher || Access || Visio || Project || ProofingTools || Teams || OneDrive;
        }
    }

    public static class OfficeCore
    {
        public static string GetDefaultIsoPath()
        {
            string dl = @"D:\DOWNLOADS";
            if (Directory.Exists(dl))
            {
                return Path.Combine(dl, "Office_Custom.iso");
            }
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads", "Office_Custom.iso");
        }

        public static string[] SplitLanguages(string languageCode)
        {
            if (string.IsNullOrWhiteSpace(languageCode))
            {
                return new string[] { "en-us" };
            }
            return languageCode.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim().ToLowerInvariant())
                .Where(s => s.Length > 0)
                .Distinct()
                .ToArray();
        }

        public static string GenerateDownloadXml(BuildOptions opt, string sourcePath)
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
                w.WriteAttributeString("SourcePath", sourcePath);
                w.WriteAttributeString("OfficeClientEdition", opt.Edition);
                w.WriteAttributeString("Channel", opt.Channel);

                w.WriteStartElement("Product");
                w.WriteAttributeString("ID", opt.Product.ProductId);
                foreach (string lang in SplitLanguages(opt.LanguageCode))
                {
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", lang);
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
            }
            return sb.ToString() + Environment.NewLine;
        }

        public static string GenerateConfigXml(BuildOptions opt, string detectedVersion, string sourcePath, bool includeUpdates)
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
                w.WriteAttributeString("OfficeClientEdition", opt.Edition);
                w.WriteAttributeString("Channel", opt.Channel);
                if (!string.IsNullOrWhiteSpace(detectedVersion))
                {
                    w.WriteAttributeString("Version", detectedVersion);
                }

                w.WriteStartElement("Product");
                w.WriteAttributeString("ID", opt.Product.ProductId);
                foreach (string lang in SplitLanguages(opt.LanguageCode))
                {
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", lang);
                    w.WriteEndElement();
                }
                foreach (string excl in opt.ExcludedApps)
                {
                    w.WriteStartElement("ExcludeApp");
                    w.WriteAttributeString("ID", excl);
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();

                if (includeUpdates)
                {
                    w.WriteStartElement("Updates");
                    w.WriteAttributeString("Enabled", "TRUE");
                    w.WriteEndElement();
                }

                w.WriteStartElement("Display");
                w.WriteAttributeString("Level", opt.ShowInstallerUi ? "Full" : "None");
                w.WriteAttributeString("AcceptEULA", opt.AcceptEula ? "TRUE" : "FALSE");
                w.WriteEndElement();

                w.WriteEndElement();
            }
            return sb.ToString() + Environment.NewLine;
        }

        public static string GetDefaultOnlineCacheFolder()
        {
            string dl = @"D:\DOWNLOADS";
            if (Directory.Exists(dl))
            {
                return Path.Combine(dl, "M365_Online_Cache");
            }
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads", "M365_Online_Cache");
        }

        public static bool HasOfflineStreamFiles(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder)) return false;
            string dataDir = Path.Combine(folder, "Office", "Data");
            if (!Directory.Exists(dataDir)) return false;
            try
            {
                return Directory.GetFiles(dataDir, "stream.*.x-none.dat", SearchOption.AllDirectories).Length > 0;
            }
            catch
            {
                return false;
            }
        }

        public static string GenerateOnlineInstallerXml(M365OnlineOptions opt, string editionOverride, bool forDownload, string offlineSourcePath)
        {
            string edition = string.IsNullOrWhiteSpace(editionOverride) ? opt.Edition : editionOverride;
            bool includeInstallSettings = !forDownload;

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
                w.WriteAttributeString("OfficeClientEdition", edition);
                w.WriteAttributeString("Channel", "Current");
                if (includeInstallSettings && opt.MigrateAndShutdown)
                {
                    w.WriteAttributeString("MigrateArch", "TRUE");
                }
                if (!string.IsNullOrWhiteSpace(offlineSourcePath))
                {
                    w.WriteAttributeString("SourcePath", offlineSourcePath);
                }

                // O365ProPlusRetail
                w.WriteStartElement("Product");
                w.WriteAttributeString("ID", "O365ProPlusRetail");
                w.WriteStartElement("Language");
                w.WriteAttributeString("ID", opt.MatchOsLanguage ? "MatchOS" : "en-US");
                if (opt.MatchOsLanguage) w.WriteAttributeString("Fallback", "en-US");
                w.WriteEndElement();

                if (!opt.Word) WriteExclude(w, "Word");
                if (!opt.Excel) WriteExclude(w, "Excel");
                if (!opt.PowerPoint) WriteExclude(w, "PowerPoint");
                if (!opt.Outlook) WriteExclude(w, "Outlook");
                if (!opt.OneNote) WriteExclude(w, "OneNote");
                if (!opt.Publisher) WriteExclude(w, "Publisher");
                if (!opt.Access) WriteExclude(w, "Access");
                if (!opt.Teams) WriteExclude(w, "Teams");
                if (!opt.OneDrive) WriteExclude(w, "OneDrive");
                WriteExclude(w, "Lync");
                WriteExclude(w, "Groove");
                WriteExclude(w, "Bing");
                w.WriteEndElement(); // Product

                if (opt.Visio)
                {
                    w.WriteStartElement("Product");
                    w.WriteAttributeString("ID", "VisioProRetail");
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", opt.MatchOsLanguage ? "MatchOS" : "en-US");
                    if (opt.MatchOsLanguage) w.WriteAttributeString("Fallback", "en-US");
                    w.WriteEndElement();
                    WriteExclude(w, "Bing");
                    w.WriteEndElement();
                }

                if (opt.Project)
                {
                    w.WriteStartElement("Product");
                    w.WriteAttributeString("ID", "ProjectProRetail");
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", opt.MatchOsLanguage ? "MatchOS" : "en-US");
                    if (opt.MatchOsLanguage) w.WriteAttributeString("Fallback", "en-US");
                    w.WriteEndElement();
                    WriteExclude(w, "Bing");
                    w.WriteEndElement();
                }

                if (opt.ProofingTools)
                {
                    w.WriteStartElement("Product");
                    w.WriteAttributeString("ID", "ProofingTools");
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", opt.MatchOsLanguage ? "MatchOS" : "en-US");
                    if (opt.MatchOsLanguage) w.WriteAttributeString("Fallback", "en-US");
                    w.WriteEndElement();
                    WriteExclude(w, "Bing");
                    w.WriteEndElement();
                }

                if (opt.MatchOsLanguage)
                {
                    w.WriteStartElement("Product");
                    w.WriteAttributeString("ID", "LanguagePack");
                    w.WriteStartElement("Language");
                    w.WriteAttributeString("ID", "MatchInstalled");
                    w.WriteEndElement();
                    WriteExclude(w, "Bing");
                    w.WriteEndElement();
                }

                w.WriteEndElement(); // Add

                if (includeInstallSettings)
                {
                    w.WriteStartElement("Updates");
                    w.WriteAttributeString("Enabled", "TRUE");
                    w.WriteEndElement();

                    w.WriteStartElement("Display");
                    w.WriteAttributeString("Level", "Full");
                    w.WriteAttributeString("AcceptEULA", "TRUE");
                    w.WriteEndElement();

                    if (opt.MigrateAndShutdown)
                    {
                        w.WriteStartElement("Property");
                        w.WriteAttributeString("Name", "ForceAppShutdown");
                        w.WriteAttributeString("Value", "TRUE");
                        w.WriteEndElement();
                    }

                    if (opt.SetDefaultFileFormats && (opt.Word || opt.Excel || opt.PowerPoint))
                    {
                        w.WriteStartElement("AppSettings");
                        if (opt.Word)
                        {
                            WriteUserSetting(w, @"Software\Microsoft\Office\16.0\Word\Options", "defaultformat", "", "REG_SZ", "word16", "L_SaveWordfilesas");
                        }
                        if (opt.Excel)
                        {
                            WriteUserSetting(w, @"Software\Microsoft\Office\16.0\Excel\Options", "defaultformat", "51", "REG_DWORD", "excel16", "L_SaveExcelfilesas");
                        }
                        if (opt.PowerPoint)
                        {
                            WriteUserSetting(w, @"Software\Microsoft\Office\16.0\PowerPoint\Options", "defaultformat", "27", "REG_DWORD", "ppt16", "L_SavePowerPointfilesas");
                        }
                        w.WriteEndElement();
                    }
                }

                w.WriteEndElement(); // Configuration
            }
            return sb.ToString() + Environment.NewLine;
        }

        private static void WriteExclude(XmlWriter w, string id)
        {
            w.WriteStartElement("ExcludeApp");
            w.WriteAttributeString("ID", id);
            w.WriteEndElement();
        }

        private static void WriteUserSetting(XmlWriter w, string key, string name, string value, string type, string app, string id)
        {
            w.WriteStartElement("User");
            w.WriteAttributeString("Key", key);
            w.WriteAttributeString("Name", name);
            w.WriteAttributeString("Value", value);
            w.WriteAttributeString("Type", type);
            w.WriteAttributeString("App", app);
            w.WriteAttributeString("Id", id);
            w.WriteEndElement();
        }

        public static string GenerateProductIni(BuildOptions opt, string detectedVersion)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("[OfficeProfile]");
            sb.AppendLine("ProductName=" + opt.Product.DisplayName);
            sb.AppendLine("ProductId=" + opt.Product.ProductId);
            sb.AppendLine("Edition=" + opt.Edition);
            sb.AppendLine("Channel=" + opt.Channel);
            sb.AppendLine("Language=" + opt.LanguageCode);
            sb.AppendLine("Version=" + (detectedVersion ?? string.Empty));
            sb.AppendLine("DefaultApps=" + string.Join(",", opt.IncludedApps));
            return sb.ToString();
        }

        public static string GenerateSetupBat()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("@echo off");
            sb.AppendLine("cd /d \"%~dp0\"");
            sb.AppendLine("start \"\" \"%~dp0Setup.exe\"");
            sb.AppendLine("exit /b");
            return sb.ToString();
        }

        public static string GenerateReadme(BuildOptions opt, string detectedVersion)
        {
            string included = string.Join(Environment.NewLine + "  - ", opt.IncludedApps);
            string excluded = opt.ExcludedApps.Count > 0 ? string.Join(", ", opt.ExcludedApps) : "None";
            StringBuilder sb = new StringBuilder();
            sb.AppendLine(opt.Product.DisplayName + " (" + opt.Edition + "-bit, " + opt.LanguageCode + ") - Offline Installation ISO");
            if (!string.IsNullOrWhiteSpace(detectedVersion))
            {
                sb.AppendLine("Version: " + detectedVersion + " (" + opt.Channel + " Channel)");
            }
            sb.AppendLine("Created with: Priexo OfficeCustomBuilder (Standalone Portable)");
            sb.AppendLine();
            sb.AppendLine("How to Install:");
            sb.AppendLine("  1. Right-click the .iso file and choose \"Mount\".");
            sb.AppendLine("  2. Open the mounted drive and double-click \"Setup.exe\" (or \"Setup.bat\").");
            sb.AppendLine("  3. On \"Choose the installation you want\":");
            sb.AppendLine("     - Click \"Install Now\" to install the default apps listed below.");
            sb.AppendLine("     - Click \"Customize\" to pick 'Run from My Computer' or 'Not Available' (X) for each app.");
            sb.AppendLine("  4. Approve the Administrator prompt to begin offline installation.");
            sb.AppendLine();
            sb.AppendLine("Default Included Apps (Install Now):");
            sb.AppendLine("  - " + included);
            sb.AppendLine();
            sb.AppendLine("Default Excluded Apps:");
            sb.AppendLine("  - " + excluded);
            sb.AppendLine();
            sb.AppendLine("Manual Command (Elevated CMD inside mounted drive):");
            sb.AppendLine("  files\\setup.exe /configure ConfigForISO.xml");
            sb.AppendLine();
            sb.AppendLine("Note:");
            sb.AppendLine("  Microsoft Click-to-Run (C2R) offline packages always bundle the full suite payload");
            sb.AppendLine("  (.dat files) inside Office\\Data\\. Setup.exe and ConfigForISO.xml control which apps");
            sb.AppendLine("  are installed offline.");
            return sb.ToString();
        }

        public static string DetectDownloadedVersion(string officeRootDir)
        {
            string dataDir = Path.Combine(officeRootDir, "Office", "Data");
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

        public static long GetDirectorySize(string dir)
        {
            if (!Directory.Exists(dir)) return 0;
            long total = 0;
            try
            {
                foreach (string file in Directory.GetFiles(dir, "*", SearchOption.AllDirectories))
                {
                    try { total += new FileInfo(file).Length; } catch { }
                }
            }
            catch { }
            return total;
        }

        public static int RunProcess(string fileName, string arguments, string workingDir, bool runAsAdmin, Action<string> log, CancellationToken token)
        {
            ProcessStartInfo psi = new ProcessStartInfo
            {
                FileName = fileName,
                Arguments = arguments,
                WorkingDirectory = workingDir
            };

            if (runAsAdmin)
            {
                psi.UseShellExecute = true;
                psi.Verb = "runas";
            }
            else
            {
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
            }

            using (Process proc = new Process())
            {
                proc.StartInfo = psi;
                if (!runAsAdmin)
                {
                    proc.OutputDataReceived += (s, e) => { if (!string.IsNullOrEmpty(e.Data) && log != null) log(e.Data); };
                    proc.ErrorDataReceived += (s, e) => { if (!string.IsNullOrEmpty(e.Data) && log != null) log("[ERR] " + e.Data); };
                }

                proc.Start();
                if (!runAsAdmin)
                {
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();
                }

                while (!proc.WaitForExit(300))
                {
                    if (token.IsCancellationRequested)
                    {
                        try { proc.Kill(); } catch { }
                        token.ThrowIfCancellationRequested();
                    }
                }
                proc.WaitForExit();
                return proc.ExitCode;
            }
        }

        public static void CreateUdfIso(string sourceDir, string outputIso, string volumeLabel, Action<string> log, CancellationToken token)
        {
            string outDir = Path.GetDirectoryName(outputIso);
            if (!string.IsNullOrEmpty(outDir)) Directory.CreateDirectory(outDir);
            if (File.Exists(outputIso)) File.Delete(outputIso);

            Type fsiType = Type.GetTypeFromProgID("IMAPI2FS.MsftFileSystemImage");
            if (fsiType == null)
            {
                throw new InvalidOperationException("IMAPI2FS.MsftFileSystemImage COM component is not available on this Windows system.");
            }

            object fsiObj = Activator.CreateInstance(fsiType);
            object resultImageObj = null;
            try
            {
                dynamic fsi = fsiObj;
                fsi.FileSystemsToCreate = 4; // UDF only (supports >2 GB / >4 GB files)
                fsi.UDFRevision = 0x102;
                fsi.FreeMediaBlocks = -1;
                fsi.VolumeName = string.IsNullOrWhiteSpace(volumeLabel) ? "OFFICE_CUSTOM" : volumeLabel;

                if (log != null) log("Indexing files for UDF ISO: " + sourceDir);
                fsi.Root.AddTree(sourceDir, false);

                token.ThrowIfCancellationRequested();
                if (log != null) log("Creating ISO image stream...");
                resultImageObj = fsi.CreateResultImage();
                dynamic resultImage = resultImageObj;
                IStream comStream = (IStream)resultImage.ImageStream;

                if (log != null) log("Writing ISO file: " + outputIso);
                WriteStreamToFile(comStream, outputIso, token);

                long size = new FileInfo(outputIso).Length;
                if (log != null)
                {
                    log(string.Format("ISO created successfully: {0} ({1:0.00} GB / {2:N0} bytes)", outputIso, size / 1073741824.0, size));
                }
            }
            finally
            {
                if (resultImageObj != null && Marshal.IsComObject(resultImageObj)) Marshal.ReleaseComObject(resultImageObj);
                if (fsiObj != null && Marshal.IsComObject(fsiObj)) Marshal.ReleaseComObject(fsiObj);
            }
        }

        private static void WriteStreamToFile(IStream stream, string outputPath, CancellationToken token)
        {
            byte[] buffer = new byte[4 * 1024 * 1024];
            IntPtr bytesReadPtr = Marshal.AllocHGlobal(sizeof(int));
            try
            {
                using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None, buffer.Length))
                {
                    while (true)
                    {
                        token.ThrowIfCancellationRequested();
                        Marshal.WriteInt32(bytesReadPtr, 0);
                        stream.Read(buffer, buffer.Length, bytesReadPtr);
                        int bytesRead = Marshal.ReadInt32(bytesReadPtr);
                        if (bytesRead == 0) break;
                        fs.Write(buffer, 0, bytesRead);
                    }
                }
            }
            finally
            {
                Marshal.FreeHGlobal(bytesReadPtr);
            }
        }

        public static bool SafeDeleteDirectory(string targetDir, Action<string> log)
        {
            if (string.IsNullOrWhiteSpace(targetDir) || !Directory.Exists(targetDir))
            {
                return true;
            }

            string normalizedRoot = Path.GetFullPath(targetDir).TrimEnd('\\') + "\\";

            // Terminate any lingering child setup.exe launched from inside this staging folder
            try
            {
                foreach (Process p in Process.GetProcessesByName("setup"))
                {
                    try
                    {
                        string procPath = p.MainModule != null ? p.MainModule.FileName : string.Empty;
                        if (!string.IsNullOrEmpty(procPath) && procPath.StartsWith(normalizedRoot, StringComparison.OrdinalIgnoreCase))
                        {
                            if (log != null) log("Stopping lingering temporary setup process (PID " + p.Id + ")...");
                            p.Kill();
                            p.WaitForExit(3000);
                        }
                    }
                    catch { }
                    finally { p.Dispose(); }
                }
            }
            catch { }

            for (int attempt = 1; attempt <= 6; attempt++)
            {
                try
                {
                    foreach (string file in Directory.GetFiles(targetDir, "*", SearchOption.AllDirectories))
                    {
                        try { File.SetAttributes(file, FileAttributes.Normal); } catch { }
                    }
                    Directory.Delete(targetDir, true);
                    return true;
                }
                catch (Exception ex)
                {
                    if (!(ex is IOException) && !(ex is UnauthorizedAccessException))
                    {
                        throw;
                    }
                    if (attempt == 6)
                    {
                        if (log != null)
                        {
                            log("[Note] Staging folder is still briefly locked by Windows (" + ex.Message + "). Your ISO is completely ready — you can delete this temp folder later: " + targetDir);
                        }
                        return false;
                    }
                    Thread.Sleep(800);
                }
            }
            return false;
        }

        public static bool VerifyIsoMount(string isoPath, Action<string> log, CancellationToken token)
        {
            string escaped = isoPath.Replace("'", "''");
            // Mount with -NoDriveLetter so Explorer never pops up or shows "E:\ is not accessible" after dismount!
            string script = string.Format(
                "$iso = '{0}'; $img = Mount-DiskImage -ImagePath $iso -NoDriveLetter -PassThru -ErrorAction Stop; " +
                "try {{ $vol = $img | Get-Volume; $root = $vol.Path; " +
                "Write-Output ('Verified silently (Label: ' + $vol.FileSystemLabel + ', FS: ' + $vol.FileSystem + ')'); " +
                "foreach ($req in @('Setup.exe','files\\setup.exe','ConfigForISO.xml','product.ini','Setup.bat')) {{ if (![System.IO.File]::Exists($root + $req)) {{ throw ('Missing ' + $req) }} }}; " +
                "[xml]$x = [System.IO.File]::ReadAllText($root + 'ConfigForISO.xml'); " +
                "Write-Output ('XML OK: Product=' + $x.Configuration.Add.Product.ID + ' Ver=' + $x.Configuration.Add.Version); " +
                "}} finally {{ Dismount-DiskImage -ImagePath $iso | Out-Null; Write-Output 'Dismounted cleanly.'; }}",
                escaped);

            string args = "-NoProfile -ExecutionPolicy Bypass -Command \"" + script + "\"";
            int code = RunProcess("powershell.exe", args, Environment.CurrentDirectory, false, log, token);
            return code == 0;
        }
    }
}
