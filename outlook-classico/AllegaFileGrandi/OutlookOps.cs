using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace AllegaFileGrandi
{
    /// <summary>Tutto il dialogo con Outlook (late binding: funziona con ogni versione di Outlook classico).</summary>
    internal static class OutlookOps
    {
        const int olMailItem = 0, olMail = 43, olExplorer = 34, olInspector = 35, olByValue = 1, olFormatHTML = 2;
        const string PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B";
        const string PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";
        const string PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E";

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();

        public static void Run(dynamic app, object context)
        {
            CleanOldTemp();
            dynamic mail = FindMail(app, context);
            if (mail == null) return;

            string work = Path.Combine(TempRoot, DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N").Substring(0, 6));
            string origDir = Path.Combine(work, "originali"), outDir = Path.Combine(work, "ottimizzati");
            Directory.CreateDirectory(origDir); Directory.CreateDirectory(outDir);
            try
            {
                List<SourceFile> files = CollectAttachments(mail, origDir);
                int recipients = 0;
                try { recipients = mail.Recipients.Count; } catch { }

                using (var form = new OptimizeForm(files, origDir, outDir, recipients > 0))
                {
                    var owner = new WindowWrapper(GetForegroundWindow());
                    if (form.ShowDialog(owner) != DialogResult.OK || form.Result == null) return;
                    Apply(app, mail, files, form.Result);
                }
            }
            finally
            {
                try { Directory.Delete(work, true); } catch { }
            }
        }

        static dynamic FindMail(dynamic app, object context)
        {
            dynamic ctx = context;
            int cls = 0;
            try { cls = ctx.Class; } catch { }
            dynamic item = null;
            if (cls == olInspector) item = ctx.CurrentItem;
            else
            {
                dynamic explorer = cls == olExplorer ? ctx : app.ActiveExplorer();
                try { item = explorer?.ActiveInlineResponse; } catch { }
                if (item == null)
                {
                    // finestra principale: si apre una nuova mail e si scelgono i file dal disco
                    item = app.CreateItem(olMailItem);
                    item.Display(false);
                }
            }
            int itemClass = 0;
            try { itemClass = item.Class; } catch { }
            if (itemClass != olMail)
            {
                MessageBox.Show("Questa funzione lavora solo sui messaggi di posta.", "Allega File Grandi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return null;
            }
            return item;
        }

        static List<SourceFile> CollectAttachments(dynamic mail, string dir)
        {
            var list = new List<SourceFile>();
            dynamic atts = mail.Attachments;
            int n = atts.Count;
            string html = "";
            try { html = mail.HTMLBody ?? ""; } catch { }
            for (int i = 1; i <= n; i++)
            {
                dynamic a = atts.Item(i);
                try
                {
                    if ((int)a.Type != olByValue) continue;
                    if (IsInline(a, html)) continue; // immagini nel testo (firme, loghi): non si toccano
                    string name = a.FileName;
                    var path = Compressor.UniquePath(dir, name);
                    a.SaveAsFile(path);
                    list.Add(new SourceFile { Path = path, Name = name, Size = new FileInfo(path).Length, AttIndex = i });
                }
                catch (Exception ex) { Log.Write("Allegato " + i + " saltato: " + ex.Message); }
            }
            return list;
        }

        static bool IsInline(dynamic a, string html)
        {
            try { if ((bool)a.PropertyAccessor.GetProperty(PR_ATTACHMENT_HIDDEN)) return true; } catch { }
            try
            {
                string cid = a.PropertyAccessor.GetProperty(PR_ATTACH_CONTENT_ID);
                if (!string.IsNullOrEmpty(cid) && html.IndexOf("cid:" + cid, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            catch { }
            return false;
        }

        static string StripPart(string s) => Regex.Replace(s ?? "", @"\s*\(parte \d+/\d+\)\s*$", "", RegexOptions.IgnoreCase).Trim();

        static void Apply(dynamic app, dynamic mail, List<SourceFile> original, Plan plan)
        {
            // 1. togli dalla mail gli allegati originali: quelli tolti dalla lista e quelli sostituiti
            var keepIdx = new HashSet<int>(plan.Items.Where(i => i.TooBig && i.Source.AttIndex > 0).Select(i => i.Source.AttIndex));
            var remove = original.Select(f => f.AttIndex).Where(i => i > 0 && !keepIdx.Contains(i)).OrderByDescending(i => i).ToList();
            foreach (var idx in remove)
            {
                try { mail.Attachments.Remove(idx); } catch (Exception ex) { Log.Write("Rimozione allegato " + idx + ": " + ex.Message); }
            }

            int n = plan.Groups.Count;
            if (n == 0) return;
            AttachGroup(mail, plan.Groups[0]);
            if (n == 1) return;

            string subject = "";
            try { subject = mail.Subject; } catch { }
            string baseSubj = StripPart(subject);
            if (baseSubj.Length == 0) baseSubj = "Invio file";
            mail.Subject = $"{baseSubj} (parte 1/{n})";
            AddNote(mail, $"Parte 1 di {n}: gli altri allegati arrivano in {n - 1} mail separate con lo stesso oggetto.");

            for (int k = 2; k <= n; k++)
            {
                dynamic m = app.CreateItem(olMailItem);
                try { m.SendUsingAccount = mail.SendUsingAccount; } catch { }
                CopyRecipients(mail, m);
                m.Subject = $"{baseSubj} (parte {k}/{n})";
                AttachGroup(m, plan.Groups[k - 1]);
                m.Display(false); // qui Outlook aggiunge la firma
                AddNote(m, $"Parte {k} di {n} degli allegati inviati con la mail «{baseSubj}».");
            }
            try { mail.Display(false); } catch { } // riporta in primo piano la mail di partenza
            MessageBox.Show($"Ho preparato {n} mail: questa (parte 1) e altre {n - 1} aperte in finestre separate, con gli stessi destinatari.\n\nControllale e premi Invia su ognuna.",
                "Allega File Grandi", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        static void AttachGroup(dynamic mail, MailGroup g)
        {
            foreach (var it in g.Items)
                mail.Attachments.Add(it.Path, olByValue, Type.Missing, it.Name);
        }

        static void CopyRecipients(dynamic from, dynamic to)
        {
            try
            {
                foreach (dynamic r in from.Recipients)
                {
                    string addr = SmtpOf(r);
                    if (string.IsNullOrEmpty(addr)) continue;
                    dynamic nr = to.Recipients.Add(addr);
                    try { nr.Type = r.Type; } catch { }
                }
                try { to.Recipients.ResolveAll(); } catch { }
            }
            catch (Exception ex) { Log.Write("Copia destinatari: " + ex.Message); }
        }

        static string SmtpOf(dynamic r)
        {
            try { string a = r.Address; if (!string.IsNullOrEmpty(a) && a.Contains("@") && !a.StartsWith("/")) return a; } catch { }
            try { string a = r.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS); if (!string.IsNullOrEmpty(a)) return a; } catch { }
            try { string a = r.AddressEntry.GetExchangeUser().PrimarySmtpAddress; if (!string.IsNullOrEmpty(a)) return a; } catch { }
            try { return r.Name; } catch { return null; }
        }

        static void AddNote(dynamic mail, string text)
        {
            try
            {
                int fmt = mail.BodyFormat;
                if (fmt == olFormatHTML)
                {
                    string html = mail.HTMLBody ?? "";
                    string p = "<p style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#555555\">" + System.Net.WebUtility.HtmlEncode(text) + "</p>";
                    var m = Regex.Match(html, @"<body[^>]*>", RegexOptions.IgnoreCase);
                    mail.HTMLBody = m.Success ? html.Insert(m.Index + m.Length, p) : p + html;
                }
                else
                {
                    string body = mail.Body ?? "";
                    mail.Body = text + "\r\n\r\n" + body;
                }
            }
            catch (Exception ex) { Log.Write("Nota nel testo: " + ex.Message); }
        }

        // ------------------------------------------------------------ cartella temporanea
        static string TempRoot => Path.Combine(Path.GetTempPath(), "AllegaFileGrandi");

        static void CleanOldTemp()
        {
            try
            {
                if (!Directory.Exists(TempRoot)) return;
                foreach (var d in Directory.GetDirectories(TempRoot))
                    if (Directory.GetCreationTime(d) < DateTime.Now.AddDays(-1))
                        try { Directory.Delete(d, true); } catch { }
            }
            catch { }
        }

        sealed class WindowWrapper : IWin32Window
        {
            public WindowWrapper(IntPtr h) { Handle = h; }
            public IntPtr Handle { get; }
        }
    }
}
