using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace OpenConvert
{
    public sealed class MainForm : Form
    {
        // 열린사람 랩 브랜드 컬러 토큰
        private static readonly Color ColorBg = Color.FromArgb(255, 255, 255);
        private static readonly Color ColorSurface = Color.FromArgb(244, 247, 250);
        private static readonly Color ColorAccentSoft = Color.FromArgb(234, 241, 248);
        private static readonly Color ColorTextPrimary = Color.FromArgb(11, 30, 56);
        private static readonly Color ColorTextSecondary = Color.FromArgb(74, 93, 117);
        private static readonly Color ColorBorder = Color.FromArgb(220, 229, 239);
        private static readonly Color ColorPrimary = Color.FromArgb(0, 119, 182);
        private static readonly Color ColorSky = Color.FromArgb(41, 182, 246);
        private static readonly Color ColorDanger = Color.FromArgb(185, 28, 28);
        private static readonly Color ColorDangerBg = Color.FromArgb(254, 242, 242);
        private static readonly Color ColorActive = Color.FromArgb(2, 132, 199);

        private readonly List<QueueItem> _items = new List<QueueItem>();
        private readonly HashSet<string> _pathSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly AppSettings _settings;
        private readonly bool _wordInstalled;

        private Image _symbolImage;
        private volatile bool _isRunning;
        private volatile bool _cancelRequested;
        private Thread _workerThread;
        private Stopwatch _batchStopwatch;

        // UI 컨트롤
        private Panel _brandBar;
        private Panel _headerPanel;
        private PictureBox _symbolBox;
        private Label _titleLabel;
        private Label _versionBadge;
        private Label _wordStatusBadge;

        private Panel _toolbarPanel;
        private Button _btnAddFiles;
        private Button _btnAddFolder;
        private Button _btnRemoveSelected;
        private Button _btnClearList;
        private Label _dropHintLabel;

        private Panel _optionsPanel;
        private Panel _outputGroup;
        private RadioButton _rbUltraLight;
        private RadioButton _rbStandard;
        private RadioButton _rbHighQuality;
        private CheckBox _chkBookmarks;
        private CheckBox _chkOverwrite;
        private Label _presetDescLabel;
        private RadioButton _rbSameFolder;
        private RadioButton _rbCustomFolder;
        private TextBox _txtCustomFolder;
        private Button _btnBrowseFolder;

        private Panel _listHostPanel;
        private DoubleBufferedListView _listView;
        private Label _emptyHintLabel;

        private Panel _footerPanel;
        private ProgressBar _progressBar;
        private Label _progressCountLabel;
        private Label _summaryLabel;
        private Button _btnOpenOutput;
        private Button _btnStartStop;

        public MainForm(string[] initialArgs)
        {
            _settings = AppSettings.Load();
            _wordInstalled = WordPdfConverter.IsWordInstalled();
            _symbolImage = AppSettings.LoadEmbeddedSymbol();

            InitializeWindow();
            BuildLayout();
            ApplySettingsToUi();
            WireEvents();

            if (initialArgs != null && initialArgs.Length > 0)
            {
                AddInputPaths(initialArgs);
            }

            UpdateUiState();
        }

        private void InitializeWindow()
        {
            Text = Program.AppName + " " + Program.AppVersion;
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(920, 620);
            ClientSize = new Size(1000, 660);
            BackColor = ColorBg;
            ForeColor = ColorTextPrimary;
            Font = new Font("Malgun Gothic", 9.5f, FontStyle.Regular);
            AutoScaleMode = AutoScaleMode.Dpi;
            AllowDrop = true;
            KeyPreview = true;

            try
            {
                Icon appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (appIcon != null)
                {
                    Icon = appIcon;
                }
            }
            catch
            {
            }
        }

        private void BuildLayout()
        {
            // 1) 상단 3px 좌우 50:50 브랜드 분할 바
            _brandBar = new Panel();
            _brandBar.Dock = DockStyle.Top;
            _brandBar.Height = 3;
            _brandBar.Paint += delegate(object sender, PaintEventArgs e)
            {
                int half = _brandBar.Width / 2;
                using (SolidBrush leftBrush = new SolidBrush(ColorPrimary))
                using (SolidBrush rightBrush = new SolidBrush(ColorSky))
                {
                    e.Graphics.FillRectangle(leftBrush, 0, 0, half, _brandBar.Height);
                    e.Graphics.FillRectangle(rightBrush, half, 0, _brandBar.Width - half, _brandBar.Height);
                }
            };

            // 2) 상단 헤더
            _headerPanel = new Panel();
            _headerPanel.Dock = DockStyle.Top;
            _headerPanel.Height = 56;
            _headerPanel.BackColor = ColorBg;
            _headerPanel.Padding = new Padding(16, 0, 16, 0);
            _headerPanel.Paint += DrawBottomBorder;

            _symbolBox = new PictureBox();
            _symbolBox.Size = new Size(28, 28);
            _symbolBox.Location = new Point(16, 14);
            _symbolBox.SizeMode = PictureBoxSizeMode.Zoom;
            _symbolBox.BackColor = Color.Transparent;
            if (_symbolImage != null)
            {
                _symbolBox.Image = _symbolImage;
            }

            _titleLabel = new Label();
            _titleLabel.AutoSize = true;
            _titleLabel.Text = Program.AppName;
            _titleLabel.Font = new Font("Malgun Gothic", 13.5f, FontStyle.Bold);
            _titleLabel.ForeColor = ColorTextPrimary;
            _titleLabel.Location = new Point(52, 13);

            _versionBadge = new Label();
            _versionBadge.AutoSize = true;
            _versionBadge.Text = Program.AppVersion;
            _versionBadge.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Bold);
            _versionBadge.ForeColor = ColorPrimary;
            _versionBadge.BackColor = ColorAccentSoft;
            _versionBadge.Padding = new Padding(7, 3, 7, 3);
            _versionBadge.Location = new Point(142, 18);

            _wordStatusBadge = new Label();
            _wordStatusBadge.AutoSize = true;
            _wordStatusBadge.Text = _wordInstalled
                ? "초고속 엔진 · " + WordPdfConverter.GetWordStatusLabel()
                : "초고속 엔진 전용 (MS Word 미설치)";
            _wordStatusBadge.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Bold);
            _wordStatusBadge.Padding = new Padding(9, 4, 9, 4);
            _wordStatusBadge.ForeColor = ColorPrimary;
            _wordStatusBadge.BackColor = ColorAccentSoft;
            _wordStatusBadge.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _headerPanel.Controls.Add(_symbolBox);
            _headerPanel.Controls.Add(_titleLabel);
            _headerPanel.Controls.Add(_versionBadge);
            _headerPanel.Controls.Add(_wordStatusBadge);
            _headerPanel.Resize += delegate(object sender, EventArgs e)
            {
                RepositionHeaderControls();
            };

            // 3) 파일 입력 툴바
            _toolbarPanel = new Panel();
            _toolbarPanel.Dock = DockStyle.Top;
            _toolbarPanel.Height = 48;
            _toolbarPanel.BackColor = ColorBg;
            _toolbarPanel.Padding = new Padding(16, 8, 16, 8);

            _btnAddFiles = CreateSecondaryButton("파일 추가", 94);
            _btnAddFiles.Location = new Point(16, 9);

            _btnAddFolder = CreateSecondaryButton("폴더 추가", 94);
            _btnAddFolder.Location = new Point(118, 9);

            _btnRemoveSelected = CreateSecondaryButton("선택 제거", 94);
            _btnRemoveSelected.Location = new Point(220, 9);

            _btnClearList = CreateSecondaryButton("목록 비우기", 100);
            _btnClearList.Location = new Point(322, 9);

            _dropHintLabel = new Label();
            _dropHintLabel.AutoSize = true;
            _dropHintLabel.Text = "Word 파일(.docx, .doc, .rtf) 또는 폴더를 끌어다 놓으십시오.";
            _dropHintLabel.ForeColor = ColorTextSecondary;
            _dropHintLabel.Font = new Font("Malgun Gothic", 8.8f, FontStyle.Regular);
            _dropHintLabel.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _toolbarPanel.Controls.Add(_btnAddFiles);
            _toolbarPanel.Controls.Add(_btnAddFolder);
            _toolbarPanel.Controls.Add(_btnRemoveSelected);
            _toolbarPanel.Controls.Add(_btnClearList);
            _toolbarPanel.Controls.Add(_dropHintLabel);
            _toolbarPanel.Resize += delegate(object sender, EventArgs e)
            {
                _dropHintLabel.Location = new Point(
                    Math.Max(436, _toolbarPanel.ClientSize.Width - _dropHintLabel.Width - 16),
                    15);
            };

            // 4) 변환 옵션 바
            _optionsPanel = new Panel();
            _optionsPanel.Dock = DockStyle.Top;
            _optionsPanel.Height = 84;
            _optionsPanel.BackColor = ColorSurface;
            _optionsPanel.Paint += DrawTopAndBottomBorder;

            Panel presetGroup = new Panel();
            presetGroup.Location = new Point(16, 9);
            presetGroup.Size = new Size(460, 28);
            presetGroup.BackColor = Color.Transparent;

            Label lblPreset = new Label();
            lblPreset.AutoSize = true;
            lblPreset.Text = "화질";
            lblPreset.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            lblPreset.ForeColor = ColorTextPrimary;
            lblPreset.Location = new Point(0, 5);

            _rbUltraLight = new RadioButton();
            _rbUltraLight.AutoSize = true;
            _rbUltraLight.Text = "초저용량";
            _rbUltraLight.Location = new Point(56, 3);

            _rbStandard = new RadioButton();
            _rbStandard.AutoSize = true;
            _rbStandard.Text = "표준 (권장)";
            _rbStandard.Location = new Point(150, 3);

            _rbHighQuality = new RadioButton();
            _rbHighQuality.AutoSize = true;
            _rbHighQuality.Text = "고화질 (인쇄용)";
            _rbHighQuality.Location = new Point(268, 3);

            presetGroup.Controls.Add(lblPreset);
            presetGroup.Controls.Add(_rbUltraLight);
            presetGroup.Controls.Add(_rbStandard);
            presetGroup.Controls.Add(_rbHighQuality);

            _chkBookmarks = new CheckBox();
            _chkBookmarks.AutoSize = true;
            _chkBookmarks.Text = "제목 책갈피 포함";
            _chkBookmarks.Location = new Point(496, 13);

            _chkOverwrite = new CheckBox();
            _chkOverwrite.AutoSize = true;
            _chkOverwrite.Text = "기존 PDF 덮어쓰기";
            _chkOverwrite.Location = new Point(646, 13);

            _outputGroup = new Panel();
            _outputGroup.Location = new Point(16, 44);
            _outputGroup.Size = new Size(560, 30);
            _outputGroup.BackColor = Color.Transparent;

            Label lblOutput = new Label();
            lblOutput.AutoSize = true;
            lblOutput.Text = "저장 위치";
            lblOutput.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            lblOutput.ForeColor = ColorTextPrimary;
            lblOutput.Location = new Point(0, 6);

            _rbSameFolder = new RadioButton();
            _rbSameFolder.AutoSize = true;
            _rbSameFolder.Text = "원본과 같은 폴더";
            _rbSameFolder.Location = new Point(78, 4);

            _rbCustomFolder = new RadioButton();
            _rbCustomFolder.AutoSize = true;
            _rbCustomFolder.Text = "지정 폴더";
            _rbCustomFolder.Location = new Point(222, 4);

            _txtCustomFolder = new TextBox();
            _txtCustomFolder.ReadOnly = true;
            _txtCustomFolder.BackColor = ColorBg;
            _txtCustomFolder.ForeColor = ColorTextPrimary;
            _txtCustomFolder.BorderStyle = BorderStyle.FixedSingle;
            _txtCustomFolder.Location = new Point(316, 3);
            _txtCustomFolder.Size = new Size(216, 24);

            _btnBrowseFolder = CreateSecondaryButton("폴더 선택", 84);
            _btnBrowseFolder.Height = 25;
            _btnBrowseFolder.Location = new Point(538, 2);

            _outputGroup.Controls.Add(lblOutput);
            _outputGroup.Controls.Add(_rbSameFolder);
            _outputGroup.Controls.Add(_rbCustomFolder);
            _outputGroup.Controls.Add(_txtCustomFolder);
            _outputGroup.Controls.Add(_btnBrowseFolder);

            _presetDescLabel = new Label();
            _presetDescLabel.AutoSize = true;
            _presetDescLabel.ForeColor = ColorTextSecondary;
            _presetDescLabel.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Regular);

            _optionsPanel.Controls.Add(presetGroup);
            _optionsPanel.Controls.Add(_chkBookmarks);
            _optionsPanel.Controls.Add(_chkOverwrite);
            _optionsPanel.Controls.Add(_outputGroup);
            _optionsPanel.Controls.Add(_presetDescLabel);
            _optionsPanel.Resize += delegate(object sender, EventArgs e)
            {
                LayoutOptionsRow();
            };

            // 5) 하단 실행 바 (Dock=Bottom 먼저 추가)
            _footerPanel = new Panel();
            _footerPanel.Dock = DockStyle.Bottom;
            _footerPanel.Height = 76;
            _footerPanel.BackColor = ColorBg;
            _footerPanel.Paint += DrawTopBorder;

            _progressBar = new ProgressBar();
            _progressBar.Location = new Point(16, 15);
            _progressBar.Size = new Size(460, 18);
            _progressBar.Style = ProgressBarStyle.Continuous;

            _progressCountLabel = new Label();
            _progressCountLabel.AutoSize = true;
            _progressCountLabel.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            _progressCountLabel.ForeColor = ColorTextPrimary;
            _progressCountLabel.Text = "0 / 0 완료";
            _progressCountLabel.Location = new Point(486, 15);

            _summaryLabel = new Label();
            _summaryLabel.AutoSize = true;
            _summaryLabel.Font = new Font("Malgun Gothic", 8.8f, FontStyle.Regular);
            _summaryLabel.ForeColor = ColorTextSecondary;
            _summaryLabel.Text = "대기 중인 파일이 없습니다.";
            _summaryLabel.Location = new Point(16, 43);

            _btnOpenOutput = CreateSecondaryButton("결과 폴더 열기", 118);
            _btnOpenOutput.Height = 38;
            _btnOpenOutput.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _btnStartStop = new Button();
            _btnStartStop.Text = "변환 시작";
            _btnStartStop.Size = new Size(128, 38);
            _btnStartStop.FlatStyle = FlatStyle.Flat;
            _btnStartStop.FlatAppearance.BorderSize = 0;
            _btnStartStop.BackColor = ColorPrimary;
            _btnStartStop.ForeColor = Color.White;
            _btnStartStop.Font = new Font("Malgun Gothic", 10f, FontStyle.Bold);
            _btnStartStop.Cursor = Cursors.Hand;
            _btnStartStop.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _footerPanel.Controls.Add(_progressBar);
            _footerPanel.Controls.Add(_progressCountLabel);
            _footerPanel.Controls.Add(_summaryLabel);
            _footerPanel.Controls.Add(_btnOpenOutput);
            _footerPanel.Controls.Add(_btnStartStop);
            _footerPanel.Resize += delegate(object sender, EventArgs e)
            {
                int w = _footerPanel.ClientSize.Width;
                _btnStartStop.Location = new Point(w - _btnStartStop.Width - 16, 19);
                _btnOpenOutput.Location = new Point(_btnStartStop.Left - _btnOpenOutput.Width - 10, 19);
                int barWidth = Math.Max(220, _btnOpenOutput.Left - 140);
                _progressBar.Width = barWidth;
                _progressCountLabel.Location = new Point(_progressBar.Right + 12, 15);
            };

            // 6) 대기열 표 (Dock=Fill)
            _listHostPanel = new Panel();
            _listHostPanel.Dock = DockStyle.Fill;
            _listHostPanel.BackColor = ColorBg;
            _listHostPanel.Padding = new Padding(16, 12, 16, 12);

            _listView = new DoubleBufferedListView();
            _listView.Dock = DockStyle.Fill;
            _listView.View = View.Details;
            _listView.FullRowSelect = true;
            _listView.GridLines = true;
            _listView.HideSelection = false;
            _listView.MultiSelect = true;
            _listView.AllowDrop = true;
            _listView.BackColor = ColorBg;
            _listView.ForeColor = ColorTextPrimary;
            _listView.BorderStyle = BorderStyle.FixedSingle;

            _listView.Columns.Add("파일명", 270, HorizontalAlignment.Left);
            _listView.Columns.Add("원본 크기", 96, HorizontalAlignment.Right);
            _listView.Columns.Add("상태", 82, HorizontalAlignment.Center);
            _listView.Columns.Add("PDF 크기", 96, HorizontalAlignment.Right);
            _listView.Columns.Add("절감률", 78, HorizontalAlignment.Right);
            _listView.Columns.Add("소요 시간", 86, HorizontalAlignment.Right);
            _listView.Columns.Add("비고", 230, HorizontalAlignment.Left);

            _emptyHintLabel = new Label();
            _emptyHintLabel.Text = "변환할 Word 파일 또는 폴더를 끌어다 놓거나 상단에서 추가하십시오.";
            _emptyHintLabel.ForeColor = ColorTextSecondary;
            _emptyHintLabel.BackColor = ColorBg;
            _emptyHintLabel.TextAlign = ContentAlignment.MiddleCenter;
            _emptyHintLabel.AutoSize = false;
            _emptyHintLabel.AllowDrop = true;
            _emptyHintLabel.Font = new Font("Malgun Gothic", 10f, FontStyle.Regular);

            _listHostPanel.Controls.Add(_listView);
            _listHostPanel.Controls.Add(_emptyHintLabel);
            _emptyHintLabel.BringToFront();

            _listHostPanel.Resize += delegate(object sender, EventArgs e)
            {
                AdjustListLayout();
            };

            // Dock 순서: Fill 먼저, Bottom, Top(안쪽에서 바깥쪽 순)
            Controls.Add(_listHostPanel);
            Controls.Add(_footerPanel);
            Controls.Add(_optionsPanel);
            Controls.Add(_toolbarPanel);
            Controls.Add(_headerPanel);
            Controls.Add(_brandBar);

            RepositionHeaderControls();
            AdjustListLayout();
        }

        private Button CreateSecondaryButton(string text, int width)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Size = new Size(width, 30);
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderColor = ColorBorder;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = ColorAccentSoft;
            btn.BackColor = ColorBg;
            btn.ForeColor = ColorTextPrimary;
            btn.Font = new Font("Malgun Gothic", 9f, FontStyle.Regular);
            btn.Cursor = Cursors.Hand;
            return btn;
        }

        private void DrawBottomBorder(object sender, PaintEventArgs e)
        {
            Control c = (Control)sender;
            using (Pen pen = new Pen(ColorBorder))
            {
                e.Graphics.DrawLine(pen, 0, c.Height - 1, c.Width, c.Height - 1);
            }
        }

        private void DrawTopBorder(object sender, PaintEventArgs e)
        {
            Control c = (Control)sender;
            using (Pen pen = new Pen(ColorBorder))
            {
                e.Graphics.DrawLine(pen, 0, 0, c.Width, 0);
            }
        }

        private void DrawTopAndBottomBorder(object sender, PaintEventArgs e)
        {
            Control c = (Control)sender;
            using (Pen pen = new Pen(ColorBorder))
            {
                e.Graphics.DrawLine(pen, 0, 0, c.Width, 0);
                e.Graphics.DrawLine(pen, 0, c.Height - 1, c.Width, c.Height - 1);
            }
        }

        private void RepositionHeaderControls()
        {
            _versionBadge.Location = new Point(_titleLabel.Right + 8, 17);
            _wordStatusBadge.Location = new Point(
                Math.Max(_versionBadge.Right + 16, _headerPanel.ClientSize.Width - _wordStatusBadge.Width - 16),
                16);
        }

        private void AdjustListLayout()
        {
            if (_listView == null || _emptyHintLabel == null)
            {
                return;
            }

            // 빈 안내 문구를 헤더 아래 중앙 영역에 배치
            Rectangle lvBounds = _listView.Bounds;
            int topOffset = 36;
            _emptyHintLabel.SetBounds(
                lvBounds.Left + 8,
                lvBounds.Top + topOffset,
                Math.Max(100, lvBounds.Width - 16),
                Math.Max(40, lvBounds.Height - topOffset - 8));

            int fixedCols = 0;
            for (int i = 1; i < _listView.Columns.Count - 1; i++)
            {
                fixedCols += _listView.Columns[i].Width;
            }

            int avail = _listView.ClientSize.Width - fixedCols - 6;
            if (avail > 320)
            {
                int nameWidth = (int)(avail * 0.56);
                int noteWidth = avail - nameWidth;
                _listView.Columns[0].Width = Math.Max(200, nameWidth);
                _listView.Columns[6].Width = Math.Max(140, noteWidth);
            }
        }

        private void ApplySettingsToUi()
        {
            switch (_settings.Preset)
            {
                case ConversionPreset.UltraLight:
                    _rbUltraLight.Checked = true;
                    break;
                case ConversionPreset.HighQuality:
                    _rbHighQuality.Checked = true;
                    break;
                default:
                    _rbStandard.Checked = true;
                    break;
            }

            _chkBookmarks.Checked = _settings.IncludeBookmarks;
            _chkOverwrite.Checked = _settings.OverwriteExisting;
            _rbCustomFolder.Checked = _settings.UseCustomOutputDir;
            _rbSameFolder.Checked = !_settings.UseCustomOutputDir;
            _txtCustomFolder.Text = _settings.CustomOutputDir ?? string.Empty;

            UpdatePresetDescription();
        }

        private void WireEvents()
        {
            DragEnter += HandleDragEnter;
            DragDrop += HandleDragDrop;
            _listView.DragEnter += HandleDragEnter;
            _listView.DragDrop += HandleDragDrop;
            _emptyHintLabel.DragEnter += HandleDragEnter;
            _emptyHintLabel.DragDrop += HandleDragDrop;

            _btnAddFiles.Click += HandleAddFilesClick;
            _btnAddFolder.Click += HandleAddFolderClick;
            _btnRemoveSelected.Click += HandleRemoveSelectedClick;
            _btnClearList.Click += HandleClearListClick;

            _rbUltraLight.CheckedChanged += HandleOptionChanged;
            _rbStandard.CheckedChanged += HandleOptionChanged;
            _rbHighQuality.CheckedChanged += HandleOptionChanged;
            _chkBookmarks.CheckedChanged += HandleOptionChanged;
            _chkOverwrite.CheckedChanged += HandleOptionChanged;
            _rbSameFolder.CheckedChanged += HandleOptionChanged;
            _rbCustomFolder.CheckedChanged += HandleOptionChanged;
            _btnBrowseFolder.Click += HandleBrowseFolderClick;

            _listView.SelectedIndexChanged += delegate(object sender, EventArgs e)
            {
                UpdateUiState();
            };
            _listView.DoubleClick += HandleListDoubleClick;
            _listView.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Delete && !_isRunning)
                {
                    RemoveSelectedItems();
                    e.Handled = true;
                }
            };

            _btnOpenOutput.Click += HandleOpenOutputClick;
            _btnStartStop.Click += HandleStartStopClick;

            FormClosing += HandleFormClosing;
        }

        private void HandleDragEnter(object sender, DragEventArgs e)
        {
            if (!_isRunning && e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effect = DragDropEffects.Copy;
            }
            else
            {
                e.Effect = DragDropEffects.None;
            }
        }

        private void HandleDragDrop(object sender, DragEventArgs e)
        {
            if (_isRunning || e.Data == null || !e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                return;
            }

            string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (dropped != null && dropped.Length > 0)
            {
                AddInputPaths(dropped);
            }
        }

        private void HandleAddFilesClick(object sender, EventArgs e)
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "Word 파일 선택";
                dlg.Filter = "Word 문서 (*.docx;*.doc;*.rtf)|*.docx;*.doc;*.rtf|모든 파일 (*.*)|*.*";
                dlg.Multiselect = true;
                dlg.CheckFileExists = true;
                if (dlg.ShowDialog(this) == DialogResult.OK && dlg.FileNames.Length > 0)
                {
                    AddInputPaths(dlg.FileNames);
                }
            }
        }

        private void HandleAddFolderClick(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "Word 문서가 들어 있는 폴더를 선택하십시오. (하위 폴더 포함)";
                dlg.ShowNewFolderButton = false;
                if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath))
                {
                    AddInputPaths(new string[] { dlg.SelectedPath });
                }
            }
        }

        private void HandleRemoveSelectedClick(object sender, EventArgs e)
        {
            RemoveSelectedItems();
        }

        private void HandleClearListClick(object sender, EventArgs e)
        {
            if (_isRunning || _items.Count == 0)
            {
                return;
            }

            _items.Clear();
            _pathSet.Clear();
            _listView.Items.Clear();
            _progressBar.Value = 0;
            _progressCountLabel.Text = "0 / 0 완료";
            UpdateSummaryAndButtons();
        }

        private void HandleOptionChanged(object sender, EventArgs e)
        {
            UpdatePresetDescription();
            UpdateUiState();
            SaveCurrentSettings();
        }

        private void HandleBrowseFolderClick(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "PDF 파일을 저장할 폴더를 선택하십시오.";
                dlg.ShowNewFolderButton = true;
                if (!string.IsNullOrEmpty(_txtCustomFolder.Text) && Directory.Exists(_txtCustomFolder.Text))
                {
                    dlg.SelectedPath = _txtCustomFolder.Text;
                }

                if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath))
                {
                    _txtCustomFolder.Text = dlg.SelectedPath;
                    _rbCustomFolder.Checked = true;
                    SaveCurrentSettings();
                    UpdateUiState();
                }
            }
        }

        private void HandleListDoubleClick(object sender, EventArgs e)
        {
            if (_listView.SelectedIndices.Count != 1)
            {
                return;
            }

            int idx = _listView.SelectedIndices[0];
            if (idx < 0 || idx >= _items.Count)
            {
                return;
            }

            QueueItem item = _items[idx];
            if (item.Status == QueueItemStatus.Completed && !string.IsNullOrEmpty(item.OutputPath) && File.Exists(item.OutputPath))
            {
                OpenInExplorerSelect(item.OutputPath);
            }
        }

        private void HandleOpenOutputClick(object sender, EventArgs e)
        {
            string targetFile = null;
            string targetDir = null;

            if (_listView.SelectedIndices.Count == 1)
            {
                int idx = _listView.SelectedIndices[0];
                if (idx >= 0 && idx < _items.Count && !string.IsNullOrEmpty(_items[idx].OutputPath) && File.Exists(_items[idx].OutputPath))
                {
                    targetFile = _items[idx].OutputPath;
                }
            }

            if (targetFile == null)
            {
                for (int i = 0; i < _items.Count; i++)
                {
                    if (_items[i].Status == QueueItemStatus.Completed && !string.IsNullOrEmpty(_items[i].OutputPath) && File.Exists(_items[i].OutputPath))
                    {
                        targetFile = _items[i].OutputPath;
                        break;
                    }
                }
            }

            if (targetFile != null)
            {
                OpenInExplorerSelect(targetFile);
                return;
            }

            if (_rbCustomFolder.Checked && !string.IsNullOrEmpty(_txtCustomFolder.Text) && Directory.Exists(_txtCustomFolder.Text))
            {
                targetDir = _txtCustomFolder.Text;
            }
            else if (_items.Count > 0)
            {
                string dir = Path.GetDirectoryName(_items[0].SourcePath);
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                {
                    targetDir = dir;
                }
            }

            if (targetDir != null)
            {
                try
                {
                    Process.Start("explorer.exe", "\"" + targetDir + "\"");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        "폴더를 열 수 없습니다.\r\n\r\n" + ex.Message,
                        Program.AppName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
            else
            {
                MessageBox.Show(
                    "열 수 있는 결과 폴더가 없습니다. 먼저 파일을 추가하거나 변환을 실행하십시오.",
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }

        private void HandleStartStopClick(object sender, EventArgs e)
        {
            if (_isRunning)
            {
                _cancelRequested = true;
                _btnStartStop.Enabled = false;
                _btnStartStop.Text = "중지 중...";
                _summaryLabel.Text = "현재 파일 처리 후 변환을 중지합니다.";
                return;
            }

            StartConversion();
        }

        private void StartConversion()
        {
            if (_items.Count == 0)
            {
                MessageBox.Show(
                    "변환할 파일이 없습니다. Word 파일 또는 폴더를 먼저 추가하십시오.",
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            ConversionOptions options = ReadCurrentOptions();
            if (!_wordInstalled)
            {
                bool needsWord = false;
                for (int i = 0; i < _items.Count; i++)
                {
                    if (!FastDocxPdfEngine.IsEligibleCandidate(_items[i].SourcePath, options))
                    {
                        needsWord = true;
                        break;
                    }
                }
                if (needsWord)
                {
                    MessageBox.Show(
                        "이미지·복합 서식 문서, 구형 .doc/.rtf, 또는 고화질 프리셋에는 Microsoft Word가 필요합니다.\r\nMS Word 설치 여부를 확인한 뒤 다시 시도하십시오.",
                        Program.AppName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }
            }

            if (options.UseCustomOutputDir && string.IsNullOrEmpty(options.CustomOutputDir))
            {
                MessageBox.Show(
                    "저장할 폴더를 선택하십시오.",
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            SaveCurrentSettings();

            _listView.BeginUpdate();
            for (int i = 0; i < _items.Count; i++)
            {
                _items[i].ResetForRun();
                SyncListViewRow(i, _items[i]);
            }
            _listView.EndUpdate();

            _isRunning = true;
            _cancelRequested = false;
            _batchStopwatch = Stopwatch.StartNew();

            _progressBar.Minimum = 0;
            _progressBar.Maximum = _items.Count;
            _progressBar.Value = 0;
            _progressCountLabel.Text = "0 / " + _items.Count.ToString() + " 완료";
            _summaryLabel.Text = "Word 엔진을 준비하고 있습니다.";

            UpdateUiState();

            _workerThread = WordPdfConverter.StartBatchAsync(
                _items,
                options,
                delegate() { return _cancelRequested; },
                delegate(int index, QueueItem item)
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            OnItemUpdatedUi(index, item);
                        });
                    }
                },
                delegate(bool cancelled, string fatalError)
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            OnBatchCompletedUi(cancelled, fatalError);
                        });
                    }
                });
        }

        private void OnItemUpdatedUi(int index, QueueItem item)
        {
            if (index >= 0 && index < _listView.Items.Count)
            {
                SyncListViewRow(index, item);
                if (item.Status == QueueItemStatus.Converting)
                {
                    _listView.EnsureVisible(index);
                }
            }

            UpdateProgressSummary();
        }

        private void OnBatchCompletedUi(bool cancelled, string fatalError)
        {
            if (_batchStopwatch != null)
            {
                _batchStopwatch.Stop();
            }

            _isRunning = false;
            _cancelRequested = false;
            _workerThread = null;

            UpdateProgressSummary();
            UpdateUiState();

            if (!string.IsNullOrEmpty(fatalError))
            {
                MessageBox.Show(
                    "변환 작업을 진행할 수 없습니다.\r\n\r\n" + fatalError,
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            else if (cancelled)
            {
                _summaryLabel.Text = _summaryLabel.Text + " (사용자 중지)";
            }
        }

        private void HandleFormClosing(object sender, FormClosingEventArgs e)
        {
            SaveCurrentSettings();

            if (_isRunning && _workerThread != null && _workerThread.IsAlive)
            {
                DialogResult answer = MessageBox.Show(
                    "변환이 진행 중입니다. 현재 파일이 마무리된 뒤 안전하게 중지하고 종료하시겠습니까?",
                    Program.AppName,
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (answer != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }

                _cancelRequested = true;
                Enabled = false;
                // Word COM이 안전하게 Quit 및 해제될 때까지 짧게 대기 (강제 Kill 금지)
                DateTime deadline = DateTime.UtcNow.AddSeconds(15);
                while (_workerThread != null && _workerThread.IsAlive && DateTime.UtcNow < deadline)
                {
                    Application.DoEvents();
                    Thread.Sleep(50);
                }
            }

            if (_symbolImage != null)
            {
                _symbolImage.Dispose();
                _symbolImage = null;
            }
        }

        private void AddInputPaths(IEnumerable<string> paths)
        {
            List<string> validFiles = FileFilterHelper.CollectInputFiles(paths, true);
            int added = 0;

            _listView.BeginUpdate();
            for (int i = 0; i < validFiles.Count; i++)
            {
                string fullPath = validFiles[i];
                if (_pathSet.Add(fullPath))
                {
                    QueueItem item = new QueueItem(fullPath);
                    _items.Add(item);
                    ListViewItem lvi = CreateListViewItem(item);
                    _listView.Items.Add(lvi);
                    added++;
                }
            }
            _listView.EndUpdate();

            if (added == 0 && validFiles.Count == 0)
            {
                MessageBox.Show(
                    "추가할 수 있는 Word 문서(.docx, .doc, .rtf)가 없습니다.",
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }

            UpdateSummaryAndButtons();
        }

        private void RemoveSelectedItems()
        {
            if (_isRunning || _listView.SelectedIndices.Count == 0)
            {
                return;
            }

            List<int> indices = new List<int>();
            for (int i = 0; i < _listView.SelectedIndices.Count; i++)
            {
                indices.Add(_listView.SelectedIndices[i]);
            }
            indices.Sort();

            _listView.BeginUpdate();
            for (int i = indices.Count - 1; i >= 0; i--)
            {
                int idx = indices[i];
                if (idx >= 0 && idx < _items.Count)
                {
                    _pathSet.Remove(_items[idx].SourcePath);
                    _items.RemoveAt(idx);
                    _listView.Items.RemoveAt(idx);
                }
            }
            _listView.EndUpdate();

            UpdateSummaryAndButtons();
        }

        private ListViewItem CreateListViewItem(QueueItem item)
        {
            ListViewItem lvi = new ListViewItem(item.FileName);
            lvi.UseItemStyleForSubItems = false;
            lvi.ToolTipText = item.SourcePath;
            lvi.SubItems.Add(FileFilterHelper.FormatBytes(item.OriginalSize));
            lvi.SubItems.Add(FileFilterHelper.GetStatusText(item.Status));
            lvi.SubItems.Add("-");
            lvi.SubItems.Add("-");
            lvi.SubItems.Add("-");
            lvi.SubItems.Add(item.Note ?? string.Empty);
            ApplyStatusStyle(lvi, item.Status);
            return lvi;
        }

        private void SyncListViewRow(int index, QueueItem item)
        {
            ListViewItem lvi = _listView.Items[index];
            lvi.SubItems[0].Text = item.FileName;
            lvi.SubItems[1].Text = FileFilterHelper.FormatBytes(item.OriginalSize);
            lvi.SubItems[2].Text = FileFilterHelper.GetStatusText(item.Status);
            lvi.SubItems[3].Text = (item.Status == QueueItemStatus.Completed && item.PdfSize > 0)
                ? FileFilterHelper.FormatBytes(item.PdfSize)
                : "-";
            lvi.SubItems[4].Text = (item.Status == QueueItemStatus.Completed && item.PdfSize > 0)
                ? FileFilterHelper.FormatReduction(item.OriginalSize, item.PdfSize)
                : "-";
            lvi.SubItems[5].Text = (item.Status == QueueItemStatus.Completed || item.Status == QueueItemStatus.Failed)
                ? FileFilterHelper.FormatDuration(item.ElapsedMs)
                : "-";
            lvi.SubItems[6].Text = item.Note ?? string.Empty;
            ApplyStatusStyle(lvi, item.Status);
        }

        private void ApplyStatusStyle(ListViewItem lvi, QueueItemStatus status)
        {
            Color statusColor = ColorTextSecondary;
            FontStyle style = FontStyle.Regular;

            switch (status)
            {
                case QueueItemStatus.Completed:
                    statusColor = ColorPrimary;
                    style = FontStyle.Bold;
                    break;
                case QueueItemStatus.Converting:
                    statusColor = ColorActive;
                    style = FontStyle.Bold;
                    break;
                case QueueItemStatus.Failed:
                    statusColor = ColorDanger;
                    style = FontStyle.Bold;
                    break;
                case QueueItemStatus.Stopped:
                    statusColor = ColorTextSecondary;
                    break;
            }

            lvi.SubItems[2].ForeColor = statusColor;
            lvi.SubItems[2].Font = new Font(_listView.Font, style);
            lvi.SubItems[4].ForeColor = (status == QueueItemStatus.Completed) ? ColorPrimary : ColorTextSecondary;
        }

        private void LayoutOptionsRow()
        {
            if (_optionsPanel == null || _outputGroup == null || _presetDescLabel == null)
            {
                return;
            }
            int w = _optionsPanel.ClientSize.Width;
            int descLeft = Math.Max(560, w - _presetDescLabel.Width - 16);
            _presetDescLabel.Location = new Point(descLeft, 50);

            int maxOutputWidth = Math.Max(480, descLeft - _outputGroup.Left - 14);
            _outputGroup.Width = maxOutputWidth;
            int btnLeft = Math.Max(400, _outputGroup.Width - _btnBrowseFolder.Width);
            _btnBrowseFolder.Left = btnLeft;
            _txtCustomFolder.Width = Math.Max(80, btnLeft - _txtCustomFolder.Left - 8);
        }

        private void UpdatePresetDescription()
        {
            ConversionPreset preset = ReadSelectedPreset();
            _presetDescLabel.Text = FileFilterHelper.GetPresetDescription(preset);
            LayoutOptionsRow();
        }

        private ConversionPreset ReadSelectedPreset()
        {
            if (_rbUltraLight.Checked)
            {
                return ConversionPreset.UltraLight;
            }
            if (_rbHighQuality.Checked)
            {
                return ConversionPreset.HighQuality;
            }
            return ConversionPreset.Standard;
        }

        private ConversionOptions ReadCurrentOptions()
        {
            ConversionOptions opt = new ConversionOptions();
            opt.Preset = ReadSelectedPreset();
            opt.IncludeBookmarks = _chkBookmarks.Checked;
            opt.OverwriteExisting = _chkOverwrite.Checked;
            opt.UseCustomOutputDir = _rbCustomFolder.Checked;
            opt.CustomOutputDir = _txtCustomFolder.Text.Trim();
            return opt;
        }

        private void SaveCurrentSettings()
        {
            _settings.ApplyFrom(ReadCurrentOptions());
            _settings.Save();
        }

        private void UpdateSummaryAndButtons()
        {
            UpdateProgressSummary();
            UpdateUiState();
        }

        private void UpdateProgressSummary()
        {
            int total = _items.Count;
            int done = 0;
            int completed = 0;
            int failed = 0;
            long totalOrigCompleted = 0;
            long totalPdfCompleted = 0;
            long totalOrigAll = 0;

            for (int i = 0; i < total; i++)
            {
                QueueItem item = _items[i];
                totalOrigAll += item.OriginalSize;

                if (item.Status == QueueItemStatus.Completed)
                {
                    completed++;
                    done++;
                    totalOrigCompleted += item.OriginalSize;
                    totalPdfCompleted += item.PdfSize;
                }
                else if (item.Status == QueueItemStatus.Failed || item.Status == QueueItemStatus.Stopped)
                {
                    if (item.Status == QueueItemStatus.Failed)
                    {
                        failed++;
                    }
                    done++;
                }
            }

            if (total == 0)
            {
                _progressBar.Maximum = 1;
                _progressBar.Value = 0;
                _progressCountLabel.Text = "0 / 0 완료";
                _summaryLabel.Text = "대기 중인 파일이 없습니다.";
                return;
            }

            _progressBar.Maximum = total;
            _progressBar.Value = Math.Min(done, total);
            _progressCountLabel.Text = completed.ToString() + " / " + total.ToString() + " 완료";

            if (completed > 0)
            {
                string elapsedText = (_batchStopwatch != null)
                    ? FileFilterHelper.FormatDuration(_batchStopwatch.ElapsedMilliseconds)
                    : "-";
                string summary = "원본 합계 " + FileFilterHelper.FormatBytes(totalOrigCompleted)
                    + " → PDF 합계 " + FileFilterHelper.FormatBytes(totalPdfCompleted)
                    + " · 절감률 " + FileFilterHelper.FormatReduction(totalOrigCompleted, totalPdfCompleted)
                    + " · 총 소요 " + elapsedText;
                if (failed > 0)
                {
                    summary = summary + " · 실패 " + failed.ToString() + "건";
                }
                _summaryLabel.Text = summary;
            }
            else if (_isRunning)
            {
                _summaryLabel.Text = "총 " + total.ToString() + "건 (" + FileFilterHelper.FormatBytes(totalOrigAll) + ") 변환 중입니다.";
            }
            else if (failed > 0)
            {
                _summaryLabel.Text = "변환 실패 " + failed.ToString() + "건 — 비고 열의 오류 사유를 확인하십시오.";
            }
            else
            {
                _summaryLabel.Text = "총 " + total.ToString() + "건 · 원본 합계 " + FileFilterHelper.FormatBytes(totalOrigAll);
            }
        }

        private void UpdateUiState()
        {
            bool idle = !_isRunning;
            bool hasItems = (_items.Count > 0);

            _emptyHintLabel.Visible = !hasItems;
            _btnAddFiles.Enabled = idle;
            _btnAddFolder.Enabled = idle;
            _btnRemoveSelected.Enabled = idle && (_listView.SelectedIndices.Count > 0);
            _btnClearList.Enabled = idle && hasItems;

            _rbUltraLight.Enabled = idle;
            _rbStandard.Enabled = idle;
            _rbHighQuality.Enabled = idle;
            _chkBookmarks.Enabled = idle;
            _chkOverwrite.Enabled = idle;
            _rbSameFolder.Enabled = idle;
            _rbCustomFolder.Enabled = idle;
            _txtCustomFolder.Enabled = idle && _rbCustomFolder.Checked;
            _btnBrowseFolder.Enabled = idle && _rbCustomFolder.Checked;

            _btnOpenOutput.Enabled = hasItems || (_rbCustomFolder.Checked && Directory.Exists(_txtCustomFolder.Text));

            if (_isRunning)
            {
                _btnStartStop.Enabled = !_cancelRequested;
                _btnStartStop.Text = _cancelRequested ? "중지 중..." : "중지";
                _btnStartStop.BackColor = ColorDanger;
            }
            else
            {
                _btnStartStop.Enabled = hasItems;
                _btnStartStop.Text = "변환 시작";
                _btnStartStop.BackColor = _btnStartStop.Enabled ? ColorPrimary : ColorBorder;
                _btnStartStop.ForeColor = _btnStartStop.Enabled ? Color.White : ColorTextSecondary;
            }
        }

        private void OpenInExplorerSelect(string filePath)
        {
            try
            {
                Process.Start("explorer.exe", "/select,\"" + filePath + "\"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "탐색기에서 파일을 열 수 없습니다.\r\n\r\n" + ex.Message,
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private sealed class DoubleBufferedListView : ListView
        {
            public DoubleBufferedListView()
            {
                DoubleBuffered = true;
            }
        }
    }
}
