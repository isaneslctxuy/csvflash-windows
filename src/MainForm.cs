using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

namespace CSVFlash
{
    public sealed class MainForm : Form
    {
        private readonly CsvIndexEngine _engine = new CsvIndexEngine();
        private List<int> _filteredRows = null;
        private LicenseStatus _license = new LicenseStatus();
        private float _dpiScale = 1.0f;

        private Panel _topBar;
        private FlowLayoutPanel _filterBar;
        private DataGridView _grid;
        private Label _emptyHint;
        private StatusStrip _statusStrip;
        private ToolStripStatusLabel _statusMain;
        private ToolStripStatusLabel _statusRight;

        private ComboBox _cmbDelimiter;
        private ComboBox _cmbEncoding;
        private ComboBox _cmbFilterCol;
        private TextBox _txtSearch;
        private Button _btnPro;

        private string _currentPath = null;

        public MainForm(string initialFile)
        {
            using (Graphics g = CreateGraphics())
            {
                _dpiScale = Math.Max(1.0f, g.DpiX / 96.0f);
            }
            _license = LicenseManager.LoadCached();
            InitializeUi();
            UpdateProBadge();

            if (!string.IsNullOrEmpty(initialFile) && File.Exists(initialFile))
            {
                Shown += delegate { LoadCsvFile(initialFile); };
            }
        }

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        private void InitializeUi()
        {
            AutoScaleMode = AutoScaleMode.None;
            Text = "CSVFlash — Fast Offline Large CSV Viewer, Cleaner & Exporter";
            Width = Math.Min(S(1240), Screen.PrimaryScreen.WorkingArea.Width - S(40));
            Height = Math.Min(S(760), Screen.PrimaryScreen.WorkingArea.Height - S(40));
            MinimumSize = new Size(S(880), S(520));
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.5f);
            AllowDrop = true;
            DragEnter += OnDragEnterFile;
            DragDrop += OnDragDropFile;

            // 1. Top Dark Slate Toolbar (DPI-adaptive FlowLayoutPanel + Right-docked Pro CTA)
            _topBar = new Panel();
            _topBar.Dock = DockStyle.Top;
            _topBar.Height = S(58);
            _topBar.BackColor = Color.FromArgb(15, 23, 42);
            _topBar.Padding = new Padding(S(12), S(10), S(12), S(10));

            Panel rightBox = new Panel();
            rightBox.Dock = DockStyle.Right;
            rightBox.AutoSize = true;
            rightBox.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            rightBox.BackColor = Color.Transparent;
            rightBox.Padding = new Padding(S(8), 0, 0, 0);

            _btnPro = MakeTopBtn("Unlock Pro ($9.90)", Color.FromArgb(20, 184, 166), Color.FromArgb(4, 47, 46));
            _btnPro.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            _btnPro.Padding = new Padding(S(14), S(6), S(14), S(6));
            _btnPro.Margin = new Padding(0);
            _btnPro.Dock = DockStyle.Fill;
            _btnPro.Click += delegate { ShowLicenseDialog(); };
            rightBox.Controls.Add(_btnPro);

            FlowLayoutPanel leftFlow = new FlowLayoutPanel();
            leftFlow.Dock = DockStyle.Fill;
            leftFlow.FlowDirection = FlowDirection.LeftToRight;
            leftFlow.WrapContents = false;
            leftFlow.BackColor = Color.Transparent;
            leftFlow.Margin = new Padding(0);
            leftFlow.Padding = new Padding(0);

            Label lblBrand = new Label();
            lblBrand.Text = "CSVFlash";
            lblBrand.ForeColor = Color.FromArgb(45, 212, 191);
            lblBrand.Font = new Font("Segoe UI", 13f, FontStyle.Bold);
            lblBrand.AutoSize = true;
            lblBrand.Margin = new Padding(0, S(5), S(16), 0);
            leftFlow.Controls.Add(lblBrand);

            Button btnOpen = MakeTopBtn("Open CSV", Color.FromArgb(30, 41, 59), Color.White);
            btnOpen.Click += delegate { PromptOpenFile(); };
            leftFlow.Controls.Add(btnOpen);

            Button btnExportCsv = MakeTopBtn("CSV / JSON", Color.FromArgb(30, 41, 59), Color.White);
            btnExportCsv.Click += delegate { HandleExportCsvOrJson(); };
            leftFlow.Controls.Add(btnExportCsv);

            Button btnXlsx = MakeTopBtn("Excel .xlsx", Color.FromArgb(30, 41, 59), Color.FromArgb(226, 232, 240));
            btnXlsx.Click += delegate { HandleExportXlsx(); };
            leftFlow.Controls.Add(btnXlsx);

            Button btnSql = MakeTopBtn("SQL Script", Color.FromArgb(30, 41, 59), Color.FromArgb(226, 232, 240));
            btnSql.Click += delegate { HandleExportSql(); };
            leftFlow.Controls.Add(btnSql);

            Button btnDedup = MakeTopBtn("Deduplicate", Color.FromArgb(30, 41, 59), Color.FromArgb(226, 232, 240));
            btnDedup.Click += delegate { HandleDeduplicate(); };
            leftFlow.Controls.Add(btnDedup);

            Button btnSplit = MakeTopBtn("Split File", Color.FromArgb(30, 41, 59), Color.FromArgb(226, 232, 240));
            btnSplit.Click += delegate { HandleSplitFile(); };
            leftFlow.Controls.Add(btnSplit);

            Button btnStats = MakeTopBtn("Col Stats", Color.FromArgb(30, 41, 59), Color.FromArgb(226, 232, 240));
            btnStats.Click += delegate { HandleColumnStats(); };
            leftFlow.Controls.Add(btnStats);

            _topBar.Controls.Add(leftFlow);
            _topBar.Controls.Add(rightBox);

            // 2. Filter & Encoding Bar (DPI-adaptive FlowLayoutPanel — zero overlap at 100%-200% DPI)
            _filterBar = new FlowLayoutPanel();
            _filterBar.Dock = DockStyle.Top;
            _filterBar.AutoSize = true;
            _filterBar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _filterBar.FlowDirection = FlowDirection.LeftToRight;
            _filterBar.WrapContents = true;
            _filterBar.BackColor = Color.FromArgb(248, 250, 252);
            _filterBar.Padding = new Padding(S(12), S(8), S(12), S(8));
            _filterBar.BorderStyle = BorderStyle.FixedSingle;

            Label lblSearch = new Label();
            lblSearch.Text = "Search:";
            lblSearch.AutoSize = true;
            lblSearch.ForeColor = Color.FromArgb(51, 65, 85);
            lblSearch.Margin = new Padding(0, S(6), S(6), S(4));
            _filterBar.Controls.Add(lblSearch);

            _txtSearch = new TextBox();
            _txtSearch.Width = S(210);
            _txtSearch.Margin = new Padding(0, S(3), S(8), S(3));
            _txtSearch.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; ApplyFilter(); }
            };
            _filterBar.Controls.Add(_txtSearch);

            _cmbFilterCol = new ComboBox();
            _cmbFilterCol.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbFilterCol.Width = S(160);
            _cmbFilterCol.Margin = new Padding(0, S(3), S(8), S(3));
            _cmbFilterCol.Items.Add("All Columns");
            _cmbFilterCol.SelectedIndex = 0;
            _filterBar.Controls.Add(_cmbFilterCol);

            Button btnFilter = new Button();
            btnFilter.Text = "Filter";
            btnFilter.AutoSize = true;
            btnFilter.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            btnFilter.Padding = new Padding(S(10), S(3), S(10), S(3));
            btnFilter.Margin = new Padding(0, S(2), S(6), S(2));
            btnFilter.FlatStyle = FlatStyle.Flat;
            btnFilter.BackColor = Color.FromArgb(15, 23, 42);
            btnFilter.ForeColor = Color.White;
            btnFilter.FlatAppearance.BorderSize = 0;
            btnFilter.Cursor = Cursors.Hand;
            btnFilter.Click += delegate { ApplyFilter(); };
            _filterBar.Controls.Add(btnFilter);

            Button btnClear = new Button();
            btnClear.Text = "Reset";
            btnClear.AutoSize = true;
            btnClear.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            btnClear.Padding = new Padding(S(10), S(3), S(10), S(3));
            btnClear.Margin = new Padding(0, S(2), S(18), S(2));
            btnClear.FlatStyle = FlatStyle.Flat;
            btnClear.BackColor = Color.White;
            btnClear.ForeColor = Color.FromArgb(51, 65, 85);
            btnClear.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            btnClear.Cursor = Cursors.Hand;
            btnClear.Click += delegate { _txtSearch.Text = ""; ApplyFilter(); };
            _filterBar.Controls.Add(btnClear);

            Label lblDelim = new Label();
            lblDelim.Text = "Delimiter:";
            lblDelim.AutoSize = true;
            lblDelim.ForeColor = Color.FromArgb(71, 85, 105);
            lblDelim.Margin = new Padding(0, S(6), S(6), S(4));
            _filterBar.Controls.Add(lblDelim);

            _cmbDelimiter = new ComboBox();
            _cmbDelimiter.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbDelimiter.Width = S(122);
            _cmbDelimiter.Margin = new Padding(0, S(3), S(16), S(3));
            _cmbDelimiter.Items.AddRange(new object[] { "Auto", "Comma (,)", "Semicolon (;)", "Tab (\\t)", "Pipe (|)" });
            _cmbDelimiter.SelectedIndex = 0;
            _cmbDelimiter.SelectedIndexChanged += delegate { ReloadWithCurrentSettings(); };
            _filterBar.Controls.Add(_cmbDelimiter);

            Label lblEnc = new Label();
            lblEnc.Text = "Encoding:";
            lblEnc.AutoSize = true;
            lblEnc.ForeColor = Color.FromArgb(71, 85, 105);
            lblEnc.Margin = new Padding(0, S(6), S(6), S(4));
            _filterBar.Controls.Add(lblEnc);

            _cmbEncoding = new ComboBox();
            _cmbEncoding.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbEncoding.Width = S(136);
            _cmbEncoding.Margin = new Padding(0, S(3), S(4), S(3));
            _cmbEncoding.Items.AddRange(new object[] { "UTF-8", "GBK (Chinese)", "Windows-1252" });
            _cmbEncoding.SelectedIndex = 0;
            _cmbEncoding.SelectedIndexChanged += delegate { ReloadWithCurrentSettings(); };
            _filterBar.Controls.Add(_cmbEncoding);

            // 3. Status Strip
            _statusStrip = new StatusStrip();
            _statusStrip.BackColor = Color.FromArgb(241, 245, 249);
            _statusStrip.Padding = new Padding(S(6), S(2), S(10), S(2));
            _statusMain = new ToolStripStatusLabel("Ready — Drop any large CSV/TSV file here (100% offline)");
            _statusMain.Spring = true;
            _statusMain.TextAlign = ContentAlignment.MiddleLeft;
            _statusRight = new ToolStripStatusLabel("100% Local Privacy · Zero Cloud Uploads");
            _statusRight.ForeColor = Color.FromArgb(15, 118, 110);
            _statusStrip.Items.Add(_statusMain);
            _statusStrip.Items.Add(_statusRight);

            // 4. VirtualMode DataGridView
            _grid = new DataGridView();
            _grid.Dock = DockStyle.Fill;
            _grid.VirtualMode = true;
            _grid.ReadOnly = true;
            _grid.AllowUserToAddRows = false;
            _grid.AllowUserToDeleteRows = false;
            _grid.AllowUserToResizeRows = false;
            _grid.RowHeadersWidth = S(72);
            _grid.BackgroundColor = Color.White;
            _grid.BorderStyle = BorderStyle.None;
            _grid.GridColor = Color.FromArgb(226, 232, 240);
            _grid.EnableHeadersVisualStyles = false;
            _grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            _grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
            _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            _grid.ColumnHeadersHeight = S(36);
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            _grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(204, 251, 241);
            _grid.DefaultCellStyle.SelectionForeColor = Color.FromArgb(15, 23, 42);
            _grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            _grid.RowTemplate.Height = S(28);
            _grid.CellValueNeeded += OnGridCellValueNeeded;
            _grid.RowPostPaint += OnGridRowPostPaint;

            PropertyInfo pi = typeof(DataGridView).GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic);
            if (pi != null) pi.SetValue(_grid, true, null);

            // 5. Empty State Overlay
            _emptyHint = new Label();
            _emptyHint.Text = "Drop any massive CSV or TSV file here\r\n\r\nOpens 1,000,000+ rows instantaneously without Excel crashes\r\nClick 'Open CSV' above or drag a file onto this window\r\n\r\n100% Offline · Zero File Uploads";
            _emptyHint.TextAlign = ContentAlignment.MiddleCenter;
            _emptyHint.ForeColor = Color.FromArgb(100, 116, 139);
            _emptyHint.Font = new Font("Segoe UI", 12f);
            _emptyHint.Dock = DockStyle.Fill;
            _emptyHint.BackColor = Color.White;
            _emptyHint.Click += delegate { PromptOpenFile(); };
            _emptyHint.Cursor = Cursors.Hand;

            Controls.Add(_emptyHint);
            Controls.Add(_grid);
            Controls.Add(_filterBar);
            Controls.Add(_topBar);
            Controls.Add(_statusStrip);
        }

        private Button MakeTopBtn(string text, Color back, Color fore)
        {
            Button b = new Button();
            b.Text = text;
            b.AutoSize = true;
            b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            b.Padding = new Padding(S(10), S(6), S(10), S(6));
            b.Margin = new Padding(0, S(1), S(8), S(1));
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.BackColor = back;
            b.ForeColor = fore;
            b.Cursor = Cursors.Hand;
            b.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            return b;
        }

        private void UpdateProBadge()
        {
            if (_license.IsPro)
            {
                _btnPro.Text = "PRO ACTIVATED";
                _btnPro.BackColor = Color.FromArgb(16, 185, 129);
                _btnPro.ForeColor = Color.White;
            }
            else
            {
                _btnPro.Text = "Unlock Pro ($9.90)";
                _btnPro.BackColor = Color.FromArgb(20, 184, 166);
                _btnPro.ForeColor = Color.FromArgb(4, 47, 46);
            }
        }

        private void OnDragEnterFile(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effect = DragDropEffects.Copy;
        }

        private void OnDragDropFile(object sender, DragEventArgs e)
        {
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files != null && files.Length > 0)
            {
                LoadCsvFile(files[0]);
            }
        }

        private void PromptOpenFile()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Open Large CSV / TSV File";
                ofd.Filter = "CSV & TSV Files (*.csv;*.tsv;*.txt)|*.csv;*.tsv;*.txt|All Files (*.*)|*.*";
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    LoadCsvFile(ofd.FileName);
                }
            }
        }

        private char? GetSelectedDelimiter()
        {
            switch (_cmbDelimiter.SelectedIndex)
            {
                case 1: return ',';
                case 2: return ';';
                case 3: return '\t';
                case 4: return '|';
                default: return null;
            }
        }

        private Encoding GetSelectedEncoding()
        {
            switch (_cmbEncoding.SelectedIndex)
            {
                case 1: return Encoding.GetEncoding(936);
                case 2: return Encoding.GetEncoding(1252);
                default: return new UTF8Encoding(false);
            }
        }

        private void ReloadWithCurrentSettings()
        {
            if (!string.IsNullOrEmpty(_currentPath) && File.Exists(_currentPath))
            {
                LoadCsvFile(_currentPath);
            }
        }

        private void LoadCsvFile(string filePath)
        {
            try
            {
                Cursor = Cursors.WaitCursor;
                _statusMain.Text = "Indexing " + Path.GetFileName(filePath) + "...";
                Application.DoEvents();

                Stopwatch sw = Stopwatch.StartNew();
                _engine.Load(filePath, GetSelectedDelimiter(), GetSelectedEncoding());
                sw.Stop();

                _currentPath = filePath;
                _filteredRows = null;
                _txtSearch.Text = "";

                _grid.RowCount = 0;
                _grid.Columns.Clear();
                _cmbFilterCol.Items.Clear();
                _cmbFilterCol.Items.Add("All Columns");

                for (int c = 0; c < _engine.Headers.Length; c++)
                {
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
                    col.Name = "c" + c;
                    col.HeaderText = _engine.Headers[c];
                    col.SortMode = DataGridViewColumnSortMode.NotSortable;
                    col.Width = S(145);
                    _grid.Columns.Add(col);
                    _cmbFilterCol.Items.Add(_engine.Headers[c]);
                }
                _cmbFilterCol.SelectedIndex = 0;

                _emptyHint.Visible = false;
                _grid.RowCount = _engine.DataRowCount;

                string sizeStr = FormatBytes(_engine.FileSizeBytes);
                string delimName = _engine.Delimiter == '\t' ? "TAB" : _engine.Delimiter.ToString();
                Text = Path.GetFileName(filePath) + " — CSVFlash";
                _statusMain.Text = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} | {1:N0} rows | {2} cols | Delimiter: '{3}' | Indexed in {4} ms",
                    sizeStr, _engine.DataRowCount, _engine.ColumnCount, delimName, sw.ElapsedMilliseconds);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Could not open file:\r\n" + ex.Message, "CSVFlash Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void OnGridCellValueNeeded(object sender, DataGridViewCellValueEventArgs e)
        {
            int dataIdx = _filteredRows != null ? _filteredRows[e.RowIndex] : e.RowIndex;
            string[] row = _engine.GetRow(dataIdx);
            if (e.ColumnIndex < row.Length)
                e.Value = row[e.ColumnIndex];
            else
                e.Value = string.Empty;
        }

        private void OnGridRowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            int displayNum = (_filteredRows != null ? _filteredRows[e.RowIndex] : e.RowIndex) + 1;
            string numStr = displayNum.ToString(CultureInfo.InvariantCulture);
            using (SolidBrush br = new SolidBrush(Color.FromArgb(100, 116, 139)))
            {
                e.Graphics.DrawString(numStr, _grid.Font, br, e.RowBounds.Location.X + S(8), e.RowBounds.Location.Y + S(4));
            }
        }

        private void ApplyFilter()
        {
            if (_engine.DataRowCount == 0) return;
            string q = _txtSearch.Text.Trim();
            if (q.Length == 0)
            {
                _filteredRows = null;
                _grid.RowCount = _engine.DataRowCount;
                _grid.Invalidate();
                _statusMain.Text = string.Format(CultureInfo.InvariantCulture, "Showing all {0:N0} rows", _engine.DataRowCount);
                return;
            }

            Cursor = Cursors.WaitCursor;
            try
            {
                Stopwatch sw = Stopwatch.StartNew();
                int colIdx = _cmbFilterCol.SelectedIndex - 1;
                _filteredRows = _engine.FilterRows(q, colIdx);
                sw.Stop();
                _grid.RowCount = _filteredRows.Count;
                _grid.Invalidate();
                _statusMain.Text = string.Format(
                    CultureInfo.InvariantCulture,
                    "Filter '{0}': {1:N0} of {2:N0} rows matched ({3} ms)",
                    q, _filteredRows.Count, _engine.DataRowCount, sw.ElapsedMilliseconds);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private bool EnsureLoaded()
        {
            if (_engine.DataRowCount == 0 && _engine.ColumnCount == 0)
            {
                MessageBox.Show(this, "Please open a CSV file first.", "CSVFlash", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            return true;
        }

        private bool RequirePro(string featureName)
        {
            if (_license.IsPro) return true;
            DialogResult dr = MessageBox.Show(
                this,
                featureName + " is a CSVFlash Pro feature ($9.90 one-time lifetime license, zero subscriptions).\r\n\r\nWould you like to unlock Pro or enter your License Key now?",
                "Unlock CSVFlash Pro ($9.90)",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information);
            if (dr == DialogResult.Yes) ShowLicenseDialog();
            return _license.IsPro;
        }

        private void HandleExportCsvOrJson()
        {
            if (!EnsureLoaded()) return;
            int activeCount = _filteredRows != null ? _filteredRows.Count : _engine.DataRowCount;
            int maxRows = _license.IsPro ? 0 : LicenseManager.FreeExportRowLimit;

            if (!_license.IsPro && activeCount > LicenseManager.FreeExportRowLimit)
            {
                DialogResult r = MessageBox.Show(
                    this,
                    string.Format("Free edition exports up to {0:N0} rows (current selection has {1:N0} rows).\r\n\r\nClick YES to export first {0:N0} rows free, or NO to unlock Unlimited Pro ($9.90).", LicenseManager.FreeExportRowLimit, activeCount),
                    "Free Export Limit",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question);
                if (r == DialogResult.Cancel) return;
                if (r == DialogResult.No)
                {
                    ShowLicenseDialog();
                    if (!_license.IsPro) return;
                    maxRows = 0;
                }
            }

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Export Clean UTF-8 CSV or JSON";
                sfd.Filter = "UTF-8 CSV with BOM (*.csv)|*.csv|JSON Array (*.json)|*.json";
                sfd.FileName = Path.GetFileNameWithoutExtension(_currentPath) + "_clean";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                Cursor = Cursors.WaitCursor;
                try
                {
                    ExportResult res = sfd.FileName.EndsWith(".json", StringComparison.OrdinalIgnoreCase)
                        ? _engine.ExportJson(sfd.FileName, _filteredRows, maxRows)
                        : _engine.ExportCsv(sfd.FileName, _filteredRows, maxRows, false, true);
                    MessageBox.Show(this, string.Format("Exported {0:N0} rows to:\r\n{1}", res.WrittenRows, sfd.FileName), "Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                finally { Cursor = Cursors.Default; }
            }
        }

        private void HandleExportXlsx()
        {
            if (!EnsureLoaded() || !RequirePro("Native Excel (.xlsx) Export")) return;
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Export to Excel Workbook (.xlsx)";
                sfd.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
                sfd.FileName = Path.GetFileNameWithoutExtension(_currentPath) + ".xlsx";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                Cursor = Cursors.WaitCursor;
                try
                {
                    ExportResult res = _engine.ExportXlsx(sfd.FileName, _filteredRows, 0);
                    MessageBox.Show(this, string.Format("Exported {0:N0} rows to native Excel (.xlsx):\r\n{1}", res.WrittenRows, sfd.FileName), "Excel Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                finally { Cursor = Cursors.Default; }
            }
        }

        private void HandleExportSql()
        {
            if (!EnsureLoaded() || !RequirePro("SQL INSERT Script Export")) return;
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Export SQL INSERT Script";
                sfd.Filter = "SQL Script (*.sql)|*.sql";
                string tableName = Path.GetFileNameWithoutExtension(_currentPath);
                sfd.FileName = tableName + ".sql";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                Cursor = Cursors.WaitCursor;
                try
                {
                    ExportResult res = _engine.ExportSql(sfd.FileName, tableName, _filteredRows, 0);
                    MessageBox.Show(this, string.Format("Generated SQL script with {0:N0} INSERT statements:\r\n{1}", res.WrittenRows, sfd.FileName), "SQL Export Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                finally { Cursor = Cursors.Default; }
            }
        }

        private void HandleDeduplicate()
        {
            if (!EnsureLoaded() || !RequirePro("High-Speed Row Deduplication")) return;
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Save Deduplicated Clean CSV";
                sfd.Filter = "UTF-8 CSV (*.csv)|*.csv";
                sfd.FileName = Path.GetFileNameWithoutExtension(_currentPath) + "_deduped.csv";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                Cursor = Cursors.WaitCursor;
                try
                {
                    ExportResult res = _engine.ExportCsv(sfd.FileName, _filteredRows, 0, true, true);
                    MessageBox.Show(this, string.Format("Deduplication complete!\r\nKept unique rows: {0:N0}\r\nRemoved duplicates: {1:N0}\r\nSaved to: {2}", res.WrittenRows, res.DuplicatesSkipped, sfd.FileName), "CSVFlash Deduplicator", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                finally { Cursor = Cursors.Default; }
            }
        }

        private void HandleSplitFile()
        {
            if (!EnsureLoaded() || !RequirePro("Massive CSV Chunk Splitter")) return;
            string input = ShowSimplePrompt("Split Massive CSV", "Rows per chunk file (headers preserved on every file):", "50000");
            if (string.IsNullOrWhiteSpace(input)) return;
            int chunkRows;
            if (!int.TryParse(input.Trim(), out chunkRows) || chunkRows < 10)
            {
                MessageBox.Show(this, "Please enter a valid number >= 10.", "Invalid Number", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (FolderBrowserDialog fbd = new FolderBrowserDialog())
            {
                fbd.Description = "Choose folder to save split CSV chunk files";
                if (fbd.ShowDialog(this) != DialogResult.OK) return;

                Cursor = Cursors.WaitCursor;
                try
                {
                    string baseName = Path.GetFileNameWithoutExtension(_currentPath);
                    ExportResult res = _engine.SplitCsv(fbd.SelectedPath, baseName, chunkRows);
                    MessageBox.Show(this, string.Format("Split {0:N0} rows into {1} CSV files in:\r\n{2}", res.WrittenRows, res.FilesCreated, fbd.SelectedPath), "Split Complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                finally { Cursor = Cursors.Default; }
            }
        }

        private void HandleColumnStats()
        {
            if (!EnsureLoaded()) return;
            int colIdx = (_grid.CurrentCell != null) ? _grid.CurrentCell.ColumnIndex : 0;
            Cursor = Cursors.WaitCursor;
            try
            {
                ColumnStats st = _engine.ComputeColumnStats(colIdx, _filteredRows, 100000);
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("Column: " + st.ColumnName);
                sb.AppendLine("Rows Scanned: " + st.ScannedRows.ToString("N0"));
                sb.AppendLine("Non-Empty: " + st.NonEmptyCount.ToString("N0"));
                sb.AppendLine("Empty / Blank: " + st.EmptyCount.ToString("N0"));
                sb.AppendLine("Distinct Values: " + st.DistinctCount.ToString("N0") + (st.DistinctCapped ? "+" : ""));
                if (st.NumericCount > 0)
                {
                    sb.AppendLine();
                    sb.AppendLine("Numeric Values: " + st.NumericCount.ToString("N0"));
                    sb.AppendLine("Min: " + st.MinValue.ToString("N4"));
                    sb.AppendLine("Max: " + st.MaxValue.ToString("N4"));
                    sb.AppendLine("Average: " + (st.SumValue / st.NumericCount).ToString("N4"));
                    sb.AppendLine("Sum: " + st.SumValue.ToString("N2"));
                }
                MessageBox.Show(this, sb.ToString(), "Column Profile Stats", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally { Cursor = Cursors.Default; }
        }

        private void ShowLicenseDialog()
        {
            using (Form dlg = new Form())
            {
                dlg.AutoScaleMode = AutoScaleMode.None;
                dlg.Font = new Font("Segoe UI", 9.5f);
                dlg.Text = "CSVFlash Pro — Lifetime Activation ($9.90)";
                dlg.ClientSize = new Size(S(500), S(265));
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.BackColor = Color.White;

                Label info = new Label();
                info.Text = _license.IsPro
                    ? "CSVFlash Pro is active on this PC.\r\nKey: " + _license.LicenseKey
                    : "Unlock unlimited exports, native Excel (.xlsx), SQL scripts, CSV chunk splitting, and row deduplication forever for a single $9.90 payment.";
                info.Location = new Point(S(20), S(18));
                info.Size = new Size(S(460), S(62));
                dlg.Controls.Add(info);

                Label lblKey = new Label();
                lblKey.Text = "Creem License Key:";
                lblKey.Location = new Point(S(20), S(88));
                lblKey.AutoSize = true;
                dlg.Controls.Add(lblKey);

                TextBox txtKey = new TextBox();
                txtKey.Location = new Point(S(20), S(114));
                txtKey.Size = new Size(S(460), S(28));
                txtKey.Text = _license.LicenseKey ?? "";
                dlg.Controls.Add(txtKey);

                Label lblStatus = new Label();
                lblStatus.Location = new Point(S(20), S(150));
                lblStatus.Size = new Size(S(460), S(40));
                lblStatus.ForeColor = Color.FromArgb(15, 118, 110);
                dlg.Controls.Add(lblStatus);

                FlowLayoutPanel btnRow = new FlowLayoutPanel();
                btnRow.Location = new Point(S(20), S(202));
                btnRow.Size = new Size(S(460), S(44));
                btnRow.FlowDirection = FlowDirection.LeftToRight;
                btnRow.WrapContents = false;

                Button btnBuy = new Button();
                btnBuy.Text = "Buy Lifetime Pro ($9.90)";
                btnBuy.AutoSize = true;
                btnBuy.Padding = new Padding(S(12), S(6), S(12), S(6));
                btnBuy.Margin = new Padding(0, 0, S(10), 0);
                btnBuy.FlatStyle = FlatStyle.Flat;
                btnBuy.BackColor = Color.FromArgb(20, 184, 166);
                btnBuy.ForeColor = Color.FromArgb(4, 47, 46);
                btnBuy.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
                btnBuy.FlatAppearance.BorderSize = 0;
                btnBuy.Click += delegate { Process.Start(new ProcessStartInfo(LicenseManager.CreemCheckoutUrl) { UseShellExecute = true }); };
                btnRow.Controls.Add(btnBuy);

                Button btnActivate = new Button();
                btnActivate.Text = "Verify & Activate";
                btnActivate.AutoSize = true;
                btnActivate.Padding = new Padding(S(12), S(6), S(12), S(6));
                btnActivate.Margin = new Padding(0, 0, S(10), 0);
                btnActivate.FlatStyle = FlatStyle.Flat;
                btnActivate.BackColor = Color.FromArgb(15, 23, 42);
                btnActivate.ForeColor = Color.White;
                btnActivate.FlatAppearance.BorderSize = 0;
                btnActivate.Click += delegate
                {
                    btnActivate.Enabled = false;
                    lblStatus.Text = "Verifying with Creem...";
                    Application.DoEvents();
                    LicenseStatus st = LicenseManager.ActivateOnline(txtKey.Text);
                    btnActivate.Enabled = true;
                    lblStatus.Text = st.Message;
                    if (st.IsPro)
                    {
                        _license = st;
                        UpdateProBadge();
                        MessageBox.Show(dlg, st.Message, "CSVFlash Pro Unlocked", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        dlg.Close();
                    }
                };
                btnRow.Controls.Add(btnActivate);

                Button btnClose = new Button();
                btnClose.Text = "Close";
                btnClose.AutoSize = true;
                btnClose.Padding = new Padding(S(12), S(6), S(12), S(6));
                btnClose.Click += delegate { dlg.Close(); };
                btnRow.Controls.Add(btnClose);

                dlg.Controls.Add(btnRow);
                dlg.ShowDialog(this);
            }
        }

        private string ShowSimplePrompt(string title, string label, string defaultVal)
        {
            using (Form f = new Form())
            {
                f.AutoScaleMode = AutoScaleMode.None;
                f.Font = new Font("Segoe UI", 9.5f);
                f.Text = title;
                f.ClientSize = new Size(S(420), S(145));
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.StartPosition = FormStartPosition.CenterParent;
                f.MaximizeBox = false;
                f.MinimizeBox = false;
                Label l = new Label { Text = label, Location = new Point(S(16), S(16)), Size = new Size(S(388), S(26)) };
                TextBox t = new TextBox { Text = defaultVal, Location = new Point(S(16), S(48)), Size = new Size(S(388), S(28)) };
                Button ok = new Button { Text = "OK", DialogResult = DialogResult.OK, AutoSize = true, Padding = new Padding(S(14), S(4), S(14), S(4)), Location = new Point(S(230), S(92)) };
                Button cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true, Padding = new Padding(S(12), S(4), S(12), S(4)), Location = new Point(S(318), S(92)) };
                f.Controls.AddRange(new Control[] { l, t, ok, cancel });
                f.AcceptButton = ok;
                f.CancelButton = cancel;
                return f.ShowDialog(this) == DialogResult.OK ? t.Text : null;
            }
        }

        private static string FormatBytes(long bytes)
        {
            if (bytes >= 1073741824L) return string.Format(CultureInfo.InvariantCulture, "{0:0.00} GB", bytes / 1073741824.0);
            if (bytes >= 1048576L) return string.Format(CultureInfo.InvariantCulture, "{0:0.00} MB", bytes / 1048576.0);
            if (bytes >= 1024L) return string.Format(CultureInfo.InvariantCulture, "{0:0.0} KB", bytes / 1024.0);
            return bytes.ToString(CultureInfo.InvariantCulture) + " B";
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _engine.Dispose();
            base.Dispose(disposing);
        }
    }
}
