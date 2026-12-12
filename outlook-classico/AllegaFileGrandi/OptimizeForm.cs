using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace AllegaFileGrandi
{
    /// <summary>Finestra "Ottimizza allegati".</summary>
    internal sealed class OptimizeForm : Form
    {
        readonly List<SourceFile> _files;
        readonly string _origDir, _outDir;
        public Plan Result { get; private set; }

        ListView _list;
        Button _btnAdd, _btnRemove, _btnRun, _btnAttach, _btnCancel;
        ComboBox _cmbPreset;
        NumericUpDown _numMb, _numPages;
        CheckBox _chkRaster;
        RadioButton _rbSize, _rbPages;
        ProgressBar _bar;
        Label _lblStatus, _lblHint;
        TextBox _txtResult;
        bool _busy;

        public OptimizeForm(List<SourceFile> files, string origDir, string outDir, bool hasRecipients)
        {
            _files = files.ToList();
            _origDir = origDir; _outDir = outDir;
            BuildUi(hasRecipients);
            LoadSettings();
            RefreshList();
        }

        // ------------------------------------------------------------ interfaccia
        void BuildUi(bool hasRecipients)
        {
            Text = "Allega File Grandi - Ottimizza allegati";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimizeBox = false; ShowInTaskbar = false;
            ClientSize = new Size(760, 640);
            MinimumSize = new Size(640, 600);
            try
            {
                using (var s = typeof(OptimizeForm).Assembly.GetManifestResourceStream("AllegaFileGrandi.icon-32.png"))
                using (var b = new Bitmap(s)) Icon = Icon.FromHandle(b.GetHicon());
            }
            catch { }

            var intro = new Label
            {
                Text = "File da inviare (allegati della mail e file aggiunti). Puoi trascinarli qui dentro.",
                Location = new Point(12, 10), AutoSize = true
            };

            _list = new ListView
            {
                Location = new Point(12, 32), Size = new Size(736, 170), View = View.Details, FullRowSelect = true,
                HideSelection = false, AllowDrop = true, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            _list.Columns.Add("File", 330);
            _list.Columns.Add("Dimensione", 90, HorizontalAlignment.Right);
            _list.Columns.Add("Risultato", 290);
            _list.DragEnter += (s, e) => e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            _list.DragDrop += (s, e) => AddFiles((string[])e.Data.GetData(DataFormats.FileDrop));

            _btnAdd = new Button { Text = "Aggiungi file…", Location = new Point(12, 208), Size = new Size(130, 28) };
            _btnAdd.Click += (s, e) =>
            {
                using (var dlg = new OpenFileDialog { Multiselect = true, Title = "Scegli i file da inviare" })
                    if (dlg.ShowDialog(this) == DialogResult.OK) AddFiles(dlg.FileNames);
            };
            _btnRemove = new Button { Text = "Togli dalla lista", Location = new Point(148, 208), Size = new Size(130, 28) };
            _btnRemove.Click += (s, e) =>
            {
                foreach (ListViewItem it in _list.SelectedItems) _files.Remove((SourceFile)it.Tag);
                Invalidate_();
                RefreshList();
            };
            _lblHint = new Label
            {
                Location = new Point(290, 208), Size = new Size(458, 34), ForeColor = Color.DimGray,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Text = "I file tolti dalla lista vengono tolti anche dalla mail." +
                       (hasRecipients ? "" : "\nConsiglio: scrivi prima i destinatari, così le eventuali altre mail li avranno già.")
            };

            // opzioni
            var grp = new GroupBox { Text = "Opzioni", Location = new Point(12, 246), Size = new Size(736, 132), Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            var lblQ = new Label { Text = "Qualità:", Location = new Point(12, 26), AutoSize = true };
            _cmbPreset = new ComboBox { Location = new Point(120, 22), Size = new Size(260, 24), DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbPreset.Items.AddRange(Preset.All);
            var lblMb = new Label { Text = "Limite per mail:", Location = new Point(400, 26), AutoSize = true };
            _numMb = new NumericUpDown { Location = new Point(510, 22), Size = new Size(70, 24), Minimum = 1, Maximum = 500, DecimalPlaces = 0 };
            var lblMb2 = new Label { Text = "MB", Location = new Point(585, 26), AutoSize = true };
            _chkRaster = new CheckBox
            {
                Text = "PDF: compressione forte (ogni pagina diventa un'immagine; il testo non è più selezionabile)",
                Location = new Point(12, 56), AutoSize = true
            };
            var lblSplit = new Label { Text = "PDF troppo grandi:", Location = new Point(12, 90), AutoSize = true };
            _rbSize = new RadioButton { Text = "dividi in base alla dimensione", Location = new Point(130, 88), AutoSize = true };
            _rbPages = new RadioButton { Text = "dividi ogni", Location = new Point(350, 88), AutoSize = true };
            _numPages = new NumericUpDown { Location = new Point(440, 86), Size = new Size(60, 24), Minimum = 1, Maximum = 10000 };
            var lblPages = new Label { Text = "pagine (una mail per parte)", Location = new Point(505, 90), AutoSize = true };
            grp.Controls.AddRange(new Control[] { lblQ, _cmbPreset, lblMb, _numMb, lblMb2, _chkRaster, lblSplit, _rbSize, _rbPages, _numPages, lblPages });
            EventHandler changed = (s, e) => { if (!_loading) Invalidate_(); };
            _cmbPreset.SelectedIndexChanged += changed; _numMb.ValueChanged += changed; _numPages.ValueChanged += changed;
            _chkRaster.CheckedChanged += changed; _rbSize.CheckedChanged += changed;

            _bar = new ProgressBar { Location = new Point(12, 388), Size = new Size(736, 16), Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            _lblStatus = new Label { Location = new Point(12, 408), Size = new Size(736, 20), AutoEllipsis = true, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };

            _txtResult = new TextBox
            {
                Location = new Point(12, 432), Size = new Size(736, 158), Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                BackColor = SystemColors.Window, Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };

            _btnRun = new Button { Text = "Ottimizza", Size = new Size(120, 32), Anchor = AnchorStyles.Bottom | AnchorStyles.Right };
            _btnAttach = new Button { Text = "Allega alla mail", Size = new Size(300, 32), Enabled = false, Anchor = AnchorStyles.Bottom | AnchorStyles.Right };
            _btnCancel = new Button { Text = "Annulla", Size = new Size(100, 32), Anchor = AnchorStyles.Bottom | AnchorStyles.Right, DialogResult = DialogResult.Cancel };
            _btnCancel.Location = new Point(ClientSize.Width - 112, ClientSize.Height - 42);
            _btnAttach.Location = new Point(_btnCancel.Left - 306, _btnCancel.Top);
            _btnRun.Location = new Point(_btnAttach.Left - 126, _btnCancel.Top);
            _btnRun.Click += async (s, e) => await RunAsync();
            _btnAttach.Click += (s, e) => { SaveSettings(); DialogResult = DialogResult.OK; Close(); };
            CancelButton = _btnCancel;
            AcceptButton = _btnRun;

            Controls.AddRange(new Control[] { intro, _list, _btnAdd, _btnRemove, _lblHint, grp, _bar, _lblStatus, _txtResult, _btnRun, _btnAttach, _btnCancel });
            FormClosing += (s, e) => { if (_busy) e.Cancel = true; };
        }

        bool _loading;
        void LoadSettings()
        {
            _loading = true;
            var key = Settings.Get("preset", "bilanciata");
            _cmbPreset.SelectedItem = Preset.All.FirstOrDefault(p => p.Key == key) ?? Preset.All[1];
            _numMb.Value = decimal.TryParse(Settings.Get("maxMb", "18"), out var mb) ? Math.Max(1, Math.Min(500, mb)) : 18;
            _numPages.Value = int.TryParse(Settings.Get("pagesPer", "20"), out var pg) ? Math.Max(1, Math.Min(10000, pg)) : 20;
            _chkRaster.Checked = Settings.Get("pdfRaster", "0") == "1";
            if (Settings.Get("splitMode", "size") == "pages") _rbPages.Checked = true; else _rbSize.Checked = true;
            _loading = false;
        }

        void SaveSettings()
        {
            Settings.Set("preset", ((Preset)_cmbPreset.SelectedItem).Key);
            Settings.Set("maxMb", ((int)_numMb.Value).ToString());
            Settings.Set("pagesPer", ((int)_numPages.Value).ToString());
            Settings.Set("pdfRaster", _chkRaster.Checked ? "1" : "0");
            Settings.Set("splitMode", _rbPages.Checked ? "pages" : "size");
        }

        void AddFiles(IEnumerable<string> paths)
        {
            foreach (var p in paths)
            {
                try
                {
                    if (Directory.Exists(p)) { MessageBox.Show(this, "Le cartelle non si possono allegare: comprimile prima in uno ZIP.", Text); continue; }
                    var name = Path.GetFileName(p);
                    var copy = Compressor.UniquePath(_origDir, name);
                    File.Copy(p, copy);
                    _files.Add(new SourceFile { Path = copy, Name = name, Size = new FileInfo(copy).Length, AttIndex = 0 });
                }
                catch (Exception ex) { MessageBox.Show(this, "Non riesco a leggere " + p + ":\n" + ex.Message, Text); }
            }
            Invalidate_();
            RefreshList();
        }

        void RefreshList()
        {
            _list.BeginUpdate();
            _list.Items.Clear();
            foreach (var f in _files)
            {
                var it = new ListViewItem(new[] { f.Name, Compressor.FmtSize(f.Size), "" }) { Tag = f };
                var r = Result?.Results.FirstOrDefault(x => x.src == f).res;
                if (r != null)
                {
                    int pct = r.Original > 0 ? (int)Math.Round((1 - (double)r.Size / r.Original) * 100) : 0;
                    it.SubItems[2].Text = Compressor.FmtSize(r.Size) + (pct > 0 ? $" (−{pct}%)" : "") + " · " +
                        (r.Method != "nessuna" ? r.Method : r.Note) + (r.SplitParts > 0 ? $" · diviso in {r.SplitParts} parti" : "");
                }
                _list.Items.Add(it);
            }
            _list.EndUpdate();
            _btnRun.Enabled = _files.Count > 0 && !_busy;
            if (_files.Count == 0 && !_busy) _txtResult.Text = "Aggiungi i file da inviare con «Aggiungi file…» o trascinandoli nella lista.";
            // se l'utente ha tolto tutti gli allegati, "Allega" serve a toglierli dalla mail
            if (Result == null) _btnAttach.Enabled = false;
        }

        void Invalidate_()
        {
            Result = null;
            _btnAttach.Enabled = false;
            _btnAttach.Text = "Allega alla mail";
            _txtResult.Text = "";
            _bar.Value = 0; _lblStatus.Text = "";
        }

        Options CurrentOptions() => new Options
        {
            Preset = (Preset)_cmbPreset.SelectedItem,
            MaxBytes = (long)(_numMb.Value * 1024 * 1024),
            SplitMode = _rbPages.Checked ? "pages" : "size",
            PagesPer = (int)_numPages.Value,
            PdfRaster = _chkRaster.Checked,
        };

        async Task RunAsync()
        {
            if (_busy || _files.Count == 0) return;
            Invalidate_();
            _busy = true;
            SetEnabled(false);
            var opts = CurrentOptions();
            var files = _files.ToList();
            // pulisce i risultati di un giro precedente
            try { foreach (var f in Directory.GetFiles(_outDir)) File.Delete(f); } catch { }
            var prog = new Progress<(int pct, string msg)>(v =>
            {
                if (v.pct >= 0) _bar.Value = Math.Max(0, Math.Min(100, v.pct));
                _lblStatus.Text = v.msg;
            });
            IProgress<(int, string)> ip = prog;
            try
            {
                Result = await Task.Run(() => Planner.Process(files, opts, _outDir, (p, m) => ip.Report((p, m))));
                ShowResult();
            }
            catch (Exception ex)
            {
                Log.Write(ex);
                _txtResult.Text = "Errore: " + ex.Message;
            }
            finally
            {
                _busy = false;
                SetEnabled(true);
                RefreshList();
                if (Result != null && Result.Groups.Count > 0) { _btnAttach.Enabled = true; AcceptButton = _btnAttach; }
            }
        }

        void SetEnabled(bool on)
        {
            foreach (Control c in new Control[] { _list, _btnAdd, _btnRemove, _cmbPreset, _numMb, _numPages, _chkRaster, _rbSize, _rbPages, _btnRun, _btnCancel })
                c.Enabled = on;
        }

        void ShowResult()
        {
            var r = Result;
            long before = r.Results.Sum(x => x.res.Original), after = r.Results.Sum(x => x.res.Size);
            int pct = before > 0 ? (int)Math.Round((1 - (double)after / before) * 100) : 0;
            var sb = new StringBuilder();
            sb.AppendLine($"Risultato: {Compressor.FmtSize(before)} → {Compressor.FmtSize(after)}" + (pct > 0 ? $"  (−{pct}%)" : ""));
            sb.AppendLine();
            int n = r.Groups.Count;
            if (n == 0) sb.AppendLine("Nessun file inviabile per mail.");
            else if (n == 1) sb.AppendLine($"Tutto sta in una sola mail ({Compressor.FmtSize(r.Groups[0].Size)}).");
            else
            {
                sb.AppendLine($"Servono {n} mail (stessi destinatari, oggetto con «(parte 1/{n})», «(parte 2/{n})»…):");
                for (int i = 0; i < n; i++)
                    sb.AppendLine($"  {i + 1}. {string.Join(", ", r.Groups[i].Items.Select(x => x.Name))}  ({Compressor.FmtSize(r.Groups[i].Size)})");
            }
            if (r.Warnings.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine("Attenzione:");
                foreach (var w in r.Warnings) sb.AppendLine("• " + w);
            }
            _txtResult.Text = sb.ToString().Replace("\n", "\r\n").Replace("\r\r\n", "\r\n");
            _btnAttach.Text = n <= 1 ? "Allega alla mail" : $"Allega la parte 1 qui e crea le altre {n - 1} mail";
        }
    }
}
