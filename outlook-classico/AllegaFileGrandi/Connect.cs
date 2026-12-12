using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using AllegaFileGrandi.Interop;

namespace AllegaFileGrandi
{
    /// <summary>
    /// Punto d'ingresso del componente aggiuntivo COM. Outlook lo crea leggendo
    /// HKCU\Software\Microsoft\Office\Outlook\Addins\AllegaFileGrandi.Connect (scritto dall'installazione).
    /// </summary>
    [ComVisible(true)]
    [Guid(Connect.ClsId)]
    [ProgId(Connect.ProgIdName)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        public const string ClsId = "ED8DCF29-203B-4DC6-B5C5-91E60B0140EB";
        public const string ProgIdName = "AllegaFileGrandi.Connect";

        private dynamic _app;
        private Image _icon;

        static Connect()
        {
            // Outlook.exe non sa dove cercare le nostre librerie (PDFsharp ecc.): gliele indichiamo noi,
            // ignorando la versione richiesta (equivale ai "binding redirect").
            AppDomain.CurrentDomain.AssemblyResolve += (s, e) =>
            {
                try
                {
                    var name = new AssemblyName(e.Name).Name;
                    var path = Path.Combine(Log.AddinDir, name + ".dll");
                    return File.Exists(path) ? Assembly.LoadFrom(path) : null;
                }
                catch { return null; }
            };
        }

        public Connect() { }

        // ------------------------------------------------------------------ IDTExtensibility2
        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            _app = application;
        }
        public void OnDisconnection(int removeMode, ref Array custom) { _app = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        // ------------------------------------------------------------------ barra multifunzione
        public string GetCustomUI(string ribbonId)
        {
            switch (ribbonId)
            {
                case "Microsoft.Outlook.Mail.Compose": return ReadResource("AllegaFileGrandi.Ribbon.xml");
                case "Microsoft.Outlook.Explorer": return ReadResource("AllegaFileGrandi.RibbonExplorer.xml");
                default: return null;
            }
        }

        private static string ReadResource(string name)
        {
            using (var s = typeof(Connect).Assembly.GetManifestResourceStream(name))
            using (var r = new StreamReader(s)) return r.ReadToEnd();
        }

        /// <summary>Callback getImage: icona del pulsante.</summary>
        public object GetImage(object control)
        {
            try
            {
                if (_icon == null)
                    using (var s = typeof(Connect).Assembly.GetManifestResourceStream("AllegaFileGrandi.icon-64.png"))
                        _icon = new Bitmap(Image.FromStream(s));
                return PictureConverter.ToPictureDisp(_icon);
            }
            catch (Exception ex) { Log.Write(ex); return null; }
        }

        /// <summary>Callback onAction dei pulsanti.</summary>
        public void OnOttimizza(object control)
        {
            try
            {
                dynamic ctl = control;
                object context = null;
                try { context = ctl.Context; } catch { }
                OutlookOps.Run(_app, context);
            }
            catch (Exception ex)
            {
                Log.Write(ex);
                MessageBox.Show("Si è verificato un errore:\n\n" + ex.Message, "Allega File Grandi",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    /// <summary>Converte un'immagine .NET in IPictureDisp, il formato che Office vuole per le icone.</summary>
    internal sealed class PictureConverter : AxHost
    {
        private PictureConverter() : base(string.Empty) { }
        public static object ToPictureDisp(Image image) => GetIPictureDispFromPicture(image);
    }

    internal static class Log
    {
        public static string AddinDir => Path.GetDirectoryName(new Uri(typeof(Log).Assembly.CodeBase).LocalPath);
        public static void Write(object msg)
        {
            try
            {
                File.AppendAllText(Path.Combine(Path.GetTempPath(), "AllegaFileGrandi.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + Environment.NewLine);
            }
            catch { }
        }
    }
}
