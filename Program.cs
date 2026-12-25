using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace OfficeCustomBuilder
{
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            if (args != null && args.Length > 0 && args[0] == "--selftest")
            {
                string logPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selftest.log");
                return RunSelfTest(logPath);
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }

        private static int RunSelfTest(string logPath)
        {
            List<string> lines = new List<string>();
            Action<string> emit = s => { lines.Add(s); Console.WriteLine(s); };
            string tempDir = Path.Combine(Path.GetTempPath(), "OfficeCustomBuilder_SelfTest_" + Guid.NewGuid().ToString("N"));
            string isoRoot = Path.Combine(tempDir, "iso_root");
            string testIso = Path.Combine(tempDir, "test.iso");
            try
            {
                bool hasRes = EmbeddedEngine.HasEmbeddedResources();
                emit("EMBEDDED_RESOURCES=" + hasRes);
                if (!hasRes) return 3;

                Directory.CreateDirectory(isoRoot);
                string odtPath = Path.Combine(isoRoot, "files", "setup.exe");
                string wizPath = Path.Combine(isoRoot, "Setup.exe");
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.OdtResourceName, odtPath);
                EmbeddedEngine.ExtractResourceGzip(EmbeddedEngine.WizardResourceName, wizPath);
                emit("EXTRACTED_ODT_BYTES=" + new FileInfo(odtPath).Length);
                emit("EXTRACTED_WIZARD_BYTES=" + new FileInfo(wizPath).Length);

                BuildOptions opt = new BuildOptions
                {
                    Mode = BuilderMode.CustomIso,
                    Product = OfficeCatalog.Products[0],
                    Edition = "64",
                    Channel = "Current",
                    LanguageCode = "en-us",
                    IncludedApps = new List<string> { "Word", "Excel", "PowerPoint", "Access" },
                    ExcludedApps = OfficeCatalog.Apps.Select(a => a.Id).Where(id => id != "Word" && id != "Excel" && id != "PowerPoint" && id != "Access").ToList(),
                    AcceptEula = true,
                    ShowInstallerUi = true,
                    VolumeLabel = "M365_WEPA_x64"
                };

                File.WriteAllText(Path.Combine(isoRoot, "product.ini"), OfficeCore.GenerateProductIni(opt, "16.0.20729.20116"));
                File.WriteAllText(Path.Combine(isoRoot, "ConfigForISO.xml"), OfficeCore.GenerateConfigXml(opt, "16.0.20729.20116", null, true));
                File.WriteAllText(Path.Combine(isoRoot, "Setup.bat"), OfficeCore.GenerateSetupBat());
                File.WriteAllText(Path.Combine(isoRoot, "README.txt"), OfficeCore.GenerateReadme(opt, "16.0.20729.20116"));

                // Verify Tab 5 M365 Online XML generation
                M365OnlineOptions onl = new M365OnlineOptions
                {
                    Word = true, Excel = true, PowerPoint = true,
                    Visio = true, Project = true, ProofingTools = true,
                    Edition = "64", MatchOsLanguage = true, MigrateAndShutdown = true,
                    SetDefaultFileFormats = true, DisableTelemetry = false
                };
                string onlXml = OfficeCore.GenerateOnlineInstallerXml(onl, "64", false, null);
                bool onlOk = onlXml.Contains("VisioProRetail") && onlXml.Contains("ProjectProRetail") &&
                             onlXml.Contains("ProofingTools") && onlXml.Contains("LanguagePack") &&
                             onlXml.Contains("MatchOS") && onlXml.Contains("MigrateArch") &&
                             onlXml.Contains("ForceAppShutdown") && onlXml.Contains("L_SaveExcelfilesas");
                emit("ONLINE_TAB_XML_OK=" + onlOk);
                if (!onlOk) return 5;

                // Verify 3-way radio exclusivity & strictly 4 tabs in MainForm
                using (MainForm form = new MainForm())
                {
                    bool tabCountOk = (form.TabCount == 4);
                    emit("TAB_COUNT=" + form.TabCount + " OK=" + tabCountOk);
                    if (!tabCountOk) return 6;

                    form.SetMode(BuilderMode.Install);
                    bool test1 = form.IsInstallSelected && !form.IsCustomSelected && !form.IsOnlineSelected;
                    form.SetMode(BuilderMode.CustomIso);
                    bool test2 = !form.IsInstallSelected && form.IsCustomSelected && !form.IsOnlineSelected;
                    form.SetMode(BuilderMode.M365Online);
                    bool test3 = !form.IsInstallSelected && !form.IsCustomSelected && form.IsOnlineSelected;
                    emit("RADIO_EXCLUSIVITY=" + (test1 && test2 && test3));
                    if (!(test1 && test2 && test3)) return 4;
                }

                OfficeCore.CreateUdfIso(isoRoot, testIso, "TEST_WEPA", emit, CancellationToken.None);
                bool verified = OfficeCore.VerifyIsoMount(testIso, emit, CancellationToken.None);
                emit("ISO_VERIFIED=" + verified);
                return verified ? 0 : 2;
            }
            catch (Exception ex)
            {
                emit("SELFTEST_ERROR=" + ex.ToString());
                return 1;
            }
            finally
            {
                try { File.WriteAllLines(logPath, lines.ToArray()); } catch { }
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }
    }
}
