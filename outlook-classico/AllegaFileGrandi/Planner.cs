using System;
using System.Collections.Generic;
using System.Linq;

namespace AllegaFileGrandi
{
    /// <summary>Un file da inviare: allegato gia' presente nella mail (AttIndex &gt; 0) o scelto dal disco.</summary>
    internal sealed class SourceFile
    {
        public string Path, Name;
        public long Size;
        public int AttIndex; // posizione nell'elenco allegati di Outlook (1..N), 0 = file dal disco
    }

    internal sealed class SendItem
    {
        public string Path, Name;
        public long Size;
        public bool OwnMail, TooBig;
        public SourceFile Source;
    }

    internal sealed class MailGroup
    {
        public List<SendItem> Items = new List<SendItem>();
        public long Size;
        public bool Own;
    }

    internal sealed class Plan
    {
        public List<(SourceFile src, OptimizeResult res)> Results = new List<(SourceFile, OptimizeResult)>();
        public List<SendItem> Items = new List<SendItem>();
        public List<MailGroup> Groups = new List<MailGroup>();
        public List<string> Warnings = new List<string>();
    }

    internal sealed class Options
    {
        public Preset Preset;
        public long MaxBytes;
        public string SplitMode; // "size" | "pages"
        public int PagesPer;
        public bool PdfRaster;
    }

    internal static class Planner
    {
        public static Plan Process(IList<SourceFile> files, Options o, string outDir, Action<int, string> progress)
        {
            var plan = new Plan();
            string F(long n) => Compressor.FmtSize(n);
            for (int i = 0; i < files.Count; i++)
            {
                var f = files[i];
                int pct = (int)(i * 100.0 / files.Count);
                progress(pct, $"Ottimizzo {f.Name}…");
                var r = Compressor.Optimize(f.Path, f.Name, outDir, o.Preset, o.PdfRaster, t => progress(-1, $"Ottimizzo {f.Name}: {t}"));
                plan.Results.Add((f, r));
            }

            // divisione dei PDF troppo grandi
            foreach (var (src, r) in plan.Results)
            {
                bool isPdf = r.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase);
                if (r.Size <= o.MaxBytes) { plan.Items.Add(new SendItem { Path = r.Path, Name = r.Name, Size = r.Size, Source = src }); continue; }
                if (isPdf)
                {
                    progress(-1, $"Divido {r.Name}…");
                    try
                    {
                        var parts = PdfTools.Split(r.Path, r.Name, o.SplitMode, Math.Max(1, o.PagesPer), o.MaxBytes, outDir, t => progress(-1, $"Divido {r.Name}: {t}"));
                        r.SplitParts = parts.Count;
                        foreach (var p in parts)
                        {
                            plan.Items.Add(new SendItem { Path = p.Path, Name = p.Name, Size = p.Size, OwnMail = o.SplitMode == "pages", Source = src });
                            if (p.Size > o.MaxBytes)
                                plan.Warnings.Add($"{p.Name} ({F(p.Size)}) supera comunque il limite: " +
                                    (o.SplitMode == "pages" ? "riduci le pagine per parte o " : "una singola pagina è troppo pesante: ") +
                                    "prova la compressione forte.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Log.Write("Divisione " + r.Name + ": " + ex);
                        plan.Warnings.Add($"{r.Name}: non riesco a dividerlo ({ex.Message}).");
                        plan.Items.Add(new SendItem { Path = r.Path, Name = r.Name, Size = r.Size, TooBig = true, Source = src });
                    }
                }
                else
                {
                    plan.Warnings.Add($"{r.Name} ({F(r.Size)}) è troppo grande per una mail e non si può dividere in parti apribili singolarmente." +
                        (src.AttIndex > 0 ? " Resta allegato così com'è alla mail." : " Non verrà allegato."));
                    plan.Items.Add(new SendItem { Path = r.Path, Name = r.Name, Size = r.Size, TooBig = true, Source = src });
                }
            }

            // gruppi = mail
            MailGroup cur = null;
            foreach (var it in plan.Items.Where(x => !x.TooBig))
            {
                if (it.OwnMail || cur == null || cur.Own || cur.Size + it.Size > o.MaxBytes)
                {
                    cur = new MailGroup { Own = it.OwnMail };
                    plan.Groups.Add(cur);
                }
                cur.Items.Add(it); cur.Size += it.Size;
            }
            progress(100, "Fatto.");
            return plan;
        }
    }
}
