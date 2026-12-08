using System;
using System.Collections.Specialized;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OoxmlFontCleaner.WinForms
{
    internal static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll")]
        private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr dpiContext);

        private static readonly IntPtr DpiAwarenessContextPerMonitorAwareV2 = new IntPtr(-4);

        [STAThread]
        private static void Main(string[] args)
        {
            ConfigurePerMonitorV2Dpi();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm(args));
        }

        /// <summary>
        /// .exe.config を同梱しない単一 EXE 構成でも .NET Framework 4.8 WinForms の
        /// Per-Monitor V2 高 DPI 自動スケーリングを有効化するため、WinForms 初期化前に
        /// DPI コンテキストおよび ConfigurationOptions へ同等の構成値を設定する。
        /// </summary>
        private static void ConfigurePerMonitorV2Dpi()
        {
            try
            {
                SetProcessDpiAwarenessContext(DpiAwarenessContextPerMonitorAwareV2);
                SetThreadDpiAwarenessContext(DpiAwarenessContextPerMonitorAwareV2);
            }
            catch
            {
                // 古い OS では無視
            }
            try
            {
                Assembly winFormsAsm = typeof(Application).Assembly;
                Type? configOptionsType = winFormsAsm.GetType("System.Windows.Forms.ConfigurationOptions");
                if (configOptionsType == null)
                {
                    return;
                }

                FieldInfo? optionsField = configOptionsType.GetField(
                    "applicationConfigOptions",
                    BindingFlags.Static | BindingFlags.NonPublic);
                if (optionsField == null)
                {
                    return;
                }

                var options = optionsField.GetValue(null) as NameValueCollection;
                if (options == null)
                {
                    options = new NameValueCollection();
                    optionsField.SetValue(null, options);
                }

                options["DpiAwareness"] = "PerMonitorV2";
                options["EnableWindowsFormsHighDpiAutoResizing"] = "true";

                Type? dpiHelperType = winFormsAsm.GetType("System.Windows.Forms.DpiHelper");
                if (dpiHelperType != null)
                {
                    MethodInfo? initMethod = dpiHelperType.GetMethod(
                        "InitializeDpiHelperForWinforms",
                        BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public);
                    initMethod?.Invoke(null, null);

                    // Windows 10/11 (PerMonitorV2) 向けの DPI 変更自動スケーリングフラグを確実に有効化
                    string[] boolFields =
                    {
                        "enableHighDpi",
                        "enableDpiChangedMessageHandling",
                        "enableDpiChangedHighDpiImprovements",
                        "enableToolStripHighDpiImprovements",
                        "enableSinglePassScalingOfDpiForms",
                        "enableAnchorLayoutHighDpiImprovements",
                        "enableAnchorLayoutHighDpiImprovementsV2"
                    };

                    foreach (string fieldName in boolFields)
                    {
                        FieldInfo? field = dpiHelperType.GetField(fieldName, BindingFlags.Static | BindingFlags.NonPublic);
                        if (field != null && field.FieldType == typeof(bool))
                        {
                            field.SetValue(null, true);
                        }
                    }
                }
            }
            catch
            {
                // フォールバック: app.manifest のみの DPI 設定で続行
            }
        }
    }
}
