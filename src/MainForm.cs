using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace OpenConvert
{
    public sealed partial class MainForm : Form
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
        private static readonly Color ColorActive = Color.FromArgb(2, 132, 199);

        private const int TabDocToPdf = 0;
        private const int TabImageToPdf = 1;
        private const int TabPdfMerge = 2;
        private const int TabPdfSplit = 3;
        private const int TabPdfCompress = 4;
        private const int TabPdfToImage = 5;
        private const int TabCount = 6;

        private static readonly string[] TabTitles = new string[]
        {
            "문서 → PDF",
            "이미지 → PDF",
            "PDF 합치기",
            "PDF 분할",
            "PDF 압축",
            "PDF → JPG"
        };

        private static readonly string[] TabActionLabels = new string[]
        {
            "변환 시작",
            "PDF 생성",
            "PDF 합치기",
            "PDF 분할",
            "PDF 압축",
            "이미지 변환"
        };

        private readonly List<QueueItem> _items = new List<QueueItem>();
        private readonly HashSet<string> _pathSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly AppSettings _settings;
        private readonly bool _wordInstalled;
        private readonly bool _excelInstalled;
        private readonly bool _pptInstalled;

        private Image _symbolImage;
        private volatile bool _isRunning;
        private volatile bool _cancelRequested;
        private Thread _workerThread;
        private Stopwatch _batchStopwatch;
        private int _activeTab;
        private bool _isHomeView;

        // 공통 셸 컨트롤
        private Panel _brandBar;
        private Panel _headerPanel;
        private PictureBox _symbolBox;
        private Label _titleLabel;
        private Label _versionBadge;
        private Label _brandSubLabel;
        private Label _wordStatusBadge;

        private Panel _brandStatusBar;
        private Label _brandStatusLeft;
        private Label _brandStatusRight;

        private Panel _tabBarPanel;
        private Button _btnHome;
        private readonly Button[] _tabButtons = new Button[TabCount];
        private Panel _tabContentHost;
        private readonly Panel[] _tabPanels = new Panel[TabCount];

        private Panel _footerPanel;
        private ProgressBar _progressBar;
        private Label _progressCountLabel;
        private Label _summaryLabel;
        private Button _btnOpenOutput;
        private Button _btnStartStop;

        // 탭 0: 문서 -> PDF 컨트롤
        private Panel _toolbarPanel;
        private Button _btnAddFiles;
        private Button _btnAddFolder;
        private Button _btnRemoveSelected;
        private Button _btnClearList;
        private Label _dropHintLabel;

        private Panel _optionsPanel;
        private Panel _presetGroup;
        private Label _lblPreset;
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

        public MainForm(string[] initialArgs)
        {
            _settings = AppSettings.Load();
            _wordInstalled = WordPdfConverter.IsWordInstalled();
            _excelInstalled = WordPdfConverter.IsExcelInstalled();
            _pptInstalled = WordPdfConverter.IsPowerPointInstalled();
            _symbolImage = AppSettings.LoadEmbeddedSymbol();

            InitializeWindow();
            BuildShellLayout();
            BuildDocToPdfTab(_tabPanels[TabDocToPdf]);
            BuildPdfToolTabs();
            BuildHomeHubView();
            ApplySettingsToUi();
            WireShellAndDocEvents();

            if (initialArgs != null && initialArgs.Length > 0)
            {
                RouteDroppedFilesFromHome(initialArgs);
            }
            else
            {
                ShowHomeView();
            }

            UpdateUiState();
        }

        private void InitializeWindow()
        {
            Text = Program.AppName + " " + Program.AppVersion + " · by " + Program.BrandName;
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(980, 650);
            ClientSize = new Size(1040, 690);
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

        private void BuildShellLayout()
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
            _headerPanel.Height = 54;
            _headerPanel.BackColor = ColorBg;
            _headerPanel.Padding = new Padding(16, 0, 16, 0);
            _headerPanel.Paint += DrawBottomBorder;

            _symbolBox = new PictureBox();
            _symbolBox.Size = new Size(28, 28);
            _symbolBox.Location = new Point(16, 13);
            _symbolBox.SizeMode = PictureBoxSizeMode.Zoom;
            _symbolBox.BackColor = Color.Transparent;
            _symbolBox.Cursor = Cursors.Hand;
            _symbolBox.Click += delegate(object sender, EventArgs e)
            {
                if (!_isRunning) ShowHomeView();
            };
            if (_symbolImage != null)
            {
                _symbolBox.Image = _symbolImage;
            }

            _titleLabel = new Label();
            _titleLabel.AutoSize = true;
            _titleLabel.Text = Program.AppName;
            _titleLabel.Font = new Font("Malgun Gothic", 13.5f, FontStyle.Bold);
            _titleLabel.ForeColor = ColorTextPrimary;
            _titleLabel.Location = new Point(52, 12);
            _titleLabel.Cursor = Cursors.Hand;
            _titleLabel.Click += delegate(object sender, EventArgs e)
            {
                if (!_isRunning) ShowHomeView();
            };

            _versionBadge = new Label();
            _versionBadge.AutoSize = true;
            _versionBadge.Text = Program.AppVersion;
            _versionBadge.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Bold);
            _versionBadge.ForeColor = ColorPrimary;
            _versionBadge.BackColor = ColorAccentSoft;
            _versionBadge.Padding = new Padding(7, 3, 7, 3);
            _versionBadge.Location = new Point(142, 17);

            _brandSubLabel = new Label();
            _brandSubLabel.AutoSize = true;
            _brandSubLabel.Text = "by " + Program.BrandName;
            _brandSubLabel.Font = new Font("Malgun Gothic", 9f, FontStyle.Regular);
            _brandSubLabel.ForeColor = ColorTextSecondary;
            _brandSubLabel.BackColor = Color.Transparent;

            _wordStatusBadge = new Label();
            _wordStatusBadge.AutoSize = true;
            _wordStatusBadge.Text = WordPdfConverter.GetOfficeStatusLabel();
            _wordStatusBadge.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Bold);
            _wordStatusBadge.Padding = new Padding(9, 4, 9, 4);
            _wordStatusBadge.ForeColor = ColorPrimary;
            _wordStatusBadge.BackColor = ColorAccentSoft;
            _wordStatusBadge.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _headerPanel.Controls.Add(_symbolBox);
            _headerPanel.Controls.Add(_titleLabel);
            _headerPanel.Controls.Add(_versionBadge);
            _headerPanel.Controls.Add(_brandSubLabel);
            _headerPanel.Controls.Add(_wordStatusBadge);
            _headerPanel.Resize += delegate(object sender, EventArgs e)
            {
                RepositionHeaderControls();
            };

            // 3) 상단 [← 홈] + 6개 빠른 전환 탭 바 (작업 화면 진입 시 표시)
            _tabBarPanel = new Panel();
            _tabBarPanel.Dock = DockStyle.Top;
            _tabBarPanel.Height = 40;
            _tabBarPanel.BackColor = ColorSurface;
            _tabBarPanel.Paint += DrawBottomBorder;

            _btnHome = new Button();
            _btnHome.Text = "← 홈";
            _btnHome.FlatStyle = FlatStyle.Flat;
            _btnHome.FlatAppearance.BorderSize = 0;
            _btnHome.FlatAppearance.MouseOverBackColor = ColorAccentSoft;
            _btnHome.BackColor = ColorSurface;
            _btnHome.ForeColor = ColorTextPrimary;
            _btnHome.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            _btnHome.Cursor = Cursors.Hand;
            _btnHome.Click += delegate(object sender, EventArgs e)
            {
                if (!_isRunning)
                {
                    ShowHomeView();
                }
            };
            _tabBarPanel.Controls.Add(_btnHome);

            for (int t = 0; t < TabCount; t++)
            {
                int tabIndex = t;
                Button btn = new Button();
                btn.Text = TabTitles[t];
                btn.FlatStyle = FlatStyle.Flat;
                btn.FlatAppearance.BorderSize = 0;
                btn.FlatAppearance.MouseOverBackColor = ColorAccentSoft;
                btn.Cursor = Cursors.Hand;
                btn.Font = new Font("Malgun Gothic", 9.2f, FontStyle.Regular);
                btn.Tag = tabIndex;
                btn.Paint += delegate(object sender, PaintEventArgs e)
                {
                    Button b = (Button)sender;
                    int idx = (int)b.Tag;
                    if (idx == _activeTab)
                    {
                        using (SolidBrush br = new SolidBrush(ColorPrimary))
                        {
                            e.Graphics.FillRectangle(br, 0, b.Height - 3, b.Width, 3);
                        }
                    }
                };
                btn.Click += delegate(object sender, EventArgs e)
                {
                    if (!_isRunning)
                    {
                        SelectTab(tabIndex);
                    }
                };
                _tabButtons[t] = btn;
                _tabBarPanel.Controls.Add(btn);
            }
            _tabBarPanel.Resize += delegate(object sender, EventArgs e)
            {
                LayoutTabButtons();
            };

            // 4) 공통 하단 실행 바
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
            _btnStartStop.Size = new Size(132, 38);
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
                int barWidth = Math.Max(220, _btnOpenOutput.Left - 150);
                _progressBar.Width = barWidth;
                _progressCountLabel.Location = new Point(_progressBar.Right + 12, 15);
            };

            // 5) 상시 하단 브랜드 상태바 (홈 허브 · 모든 작업 탭 공통)
            _brandStatusBar = new Panel();
            _brandStatusBar.Dock = DockStyle.Bottom;
            _brandStatusBar.Height = 28;
            _brandStatusBar.BackColor = ColorBg;
            _brandStatusBar.Paint += DrawTopBorder;

            _brandStatusLeft = new Label();
            _brandStatusLeft.AutoSize = true;
            _brandStatusLeft.Text = "※ 100% 오프라인 동작 · 외부 서버 전송 없음 · 원본 파일 무변조";
            _brandStatusLeft.Font = new Font("Malgun Gothic", 8.3f, FontStyle.Regular);
            _brandStatusLeft.ForeColor = ColorTextSecondary;
            _brandStatusLeft.Location = new Point(16, 6);

            _brandStatusRight = new Label();
            _brandStatusRight.AutoSize = true;
            _brandStatusRight.Text = Program.AppName + " " + Program.AppVersion + " · by " + Program.BrandName;
            _brandStatusRight.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Bold);
            _brandStatusRight.ForeColor = ColorTextPrimary;
            _brandStatusRight.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _brandStatusBar.Controls.Add(_brandStatusLeft);
            _brandStatusBar.Controls.Add(_brandStatusRight);
            _brandStatusBar.Resize += delegate(object sender, EventArgs e)
            {
                RepositionBrandStatusBar();
            };

            // 6) 6개 탭 컨텐츠 호스트
            _tabContentHost = new Panel();
            _tabContentHost.Dock = DockStyle.Fill;
            _tabContentHost.BackColor = ColorBg;

            for (int t = 0; t < TabCount; t++)
            {
                Panel p = new Panel();
                p.Dock = DockStyle.Fill;
                p.BackColor = ColorBg;
                p.Visible = (t == 0);
                p.AllowDrop = true;
                _tabPanels[t] = p;
                _tabContentHost.Controls.Add(p);
            }

            // Dock 순서: Fill 먼저, Bottom(안쪽 -> 최하단), Top(안쪽 -> 최상단)
            Controls.Add(_tabContentHost);
            Controls.Add(_footerPanel);
            Controls.Add(_brandStatusBar);
            Controls.Add(_tabBarPanel);
            Controls.Add(_headerPanel);
            Controls.Add(_brandBar);

            RepositionHeaderControls();
            RepositionBrandStatusBar();
            LayoutTabButtons();
        }

        private void LayoutTabButtons()
        {
            if (_tabBarPanel == null)
            {
                return;
            }
            int homeW = 74;
            if (_btnHome != null)
            {
                _btnHome.SetBounds(12, 0, homeW, _tabBarPanel.Height - 1);
            }
            int x = 12 + homeW + 8;
            int totalW = Math.Max(540, _tabBarPanel.ClientSize.Width - x - 16);
            int btnW = Math.Min(152, totalW / TabCount);
            for (int i = 0; i < TabCount; i++)
            {
                if (_tabButtons[i] != null)
                {
                    _tabButtons[i].SetBounds(x, 0, btnW, _tabBarPanel.Height - 1);
                    x += btnW;
                }
            }
        }

        private void ShowHomeView()
        {
            _isHomeView = true;
            _tabBarPanel.Visible = false;
            _tabContentHost.Visible = false;
            _footerPanel.Visible = false;
            if (_homePanel != null)
            {
                _homePanel.Visible = true;
                _homePanel.BringToFront();
                LayoutHomeHub();
            }
        }

        private void SelectTab(int tabIndex)
        {
            if (tabIndex < 0 || tabIndex >= TabCount)
            {
                return;
            }
            _isHomeView = false;
            if (_homePanel != null)
            {
                _homePanel.Visible = false;
            }
            _tabBarPanel.Visible = true;
            _tabContentHost.Visible = true;
            _footerPanel.Visible = true;

            _activeTab = tabIndex;
            for (int i = 0; i < TabCount; i++)
            {
                bool active = (i == tabIndex);
                _tabPanels[i].Visible = active;
                _tabButtons[i].BackColor = active ? ColorBg : ColorSurface;
                _tabButtons[i].ForeColor = active ? ColorPrimary : ColorTextSecondary;
                _tabButtons[i].Font = new Font("Malgun Gothic", 9.2f, active ? FontStyle.Bold : FontStyle.Regular);
                _tabButtons[i].Invalidate();
            }

            if (_activeTab == TabDocToPdf)
            {
                UpdateProgressSummary();
            }
            else
            {
                RefreshPdfTabFooter();
            }
            UpdateUiState();
        }

        private void BuildDocToPdfTab(Panel host)
        {
            // 파일 입력 툴바
            _toolbarPanel = new Panel();
            _toolbarPanel.Dock = DockStyle.Top;
            _toolbarPanel.Height = 46;
            _toolbarPanel.BackColor = ColorBg;
            _toolbarPanel.Padding = new Padding(16, 8, 16, 8);

            _btnAddFiles = CreateSecondaryButton("파일 추가", 92);
            _btnAddFiles.Location = new Point(16, 8);

            _btnAddFolder = CreateSecondaryButton("폴더 추가", 92);
            _btnAddFolder.Location = new Point(116, 8);

            _btnRemoveSelected = CreateSecondaryButton("선택 제거", 92);
            _btnRemoveSelected.Location = new Point(216, 8);

            _btnClearList = CreateSecondaryButton("목록 비우기", 98);
            _btnClearList.Location = new Point(316, 8);

            _dropHintLabel = new Label();
            _dropHintLabel.AutoSize = true;
            _dropHintLabel.Text = "Word · Excel · PPT · 보고서(.out, .txt) 파일 또는 폴더를 끌어다 놓으십시오.";
            _dropHintLabel.ForeColor = ColorTextSecondary;
            _dropHintLabel.Font = new Font("Malgun Gothic", 8.7f, FontStyle.Regular);
            _dropHintLabel.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            _toolbarPanel.Controls.Add(_btnAddFiles);
            _toolbarPanel.Controls.Add(_btnAddFolder);
            _toolbarPanel.Controls.Add(_btnRemoveSelected);
            _toolbarPanel.Controls.Add(_btnClearList);
            _toolbarPanel.Controls.Add(_dropHintLabel);
            _toolbarPanel.Resize += delegate(object sender, EventArgs e)
            {
                _dropHintLabel.Location = new Point(
                    Math.Max(426, _toolbarPanel.ClientSize.Width - _dropHintLabel.Width - 16),
                    14);
            };

            // 변환 옵션 바
            _optionsPanel = new Panel();
            _optionsPanel.Dock = DockStyle.Top;
            _optionsPanel.Height = 84;
            _optionsPanel.BackColor = ColorSurface;
            _optionsPanel.Paint += DrawTopAndBottomBorder;

            _presetGroup = new Panel();
            _presetGroup.Location = new Point(16, 9);
            _presetGroup.Size = new Size(580, 28);
            _presetGroup.BackColor = Color.Transparent;

            _lblPreset = new Label();
            _lblPreset.AutoSize = true;
            _lblPreset.Text = "모드";
            _lblPreset.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            _lblPreset.ForeColor = ColorTextPrimary;
            _lblPreset.Location = new Point(0, 5);

            _rbUltraLight = new RadioButton();
            _rbUltraLight.AutoSize = true;
            _rbUltraLight.Text = "초고속 경량 (자체 엔진)";
            _rbUltraLight.Location = new Point(44, 3);

            _rbStandard = new RadioButton();
            _rbStandard.AutoSize = true;
            _rbStandard.Text = "Word 경량 (서식 유지)";
            _rbStandard.Location = new Point(218, 3);

            _rbHighQuality = new RadioButton();
            _rbHighQuality.AutoSize = true;
            _rbHighQuality.Text = "Word 고화질 (인쇄용)";
            _rbHighQuality.Location = new Point(386, 3);

            _presetGroup.Controls.Add(_lblPreset);
            _presetGroup.Controls.Add(_rbUltraLight);
            _presetGroup.Controls.Add(_rbStandard);
            _presetGroup.Controls.Add(_rbHighQuality);

            _chkBookmarks = new CheckBox();
            _chkBookmarks.AutoSize = true;
            _chkBookmarks.Text = "제목 책갈피 포함";
            _chkBookmarks.Location = new Point(620, 13);

            _chkOverwrite = new CheckBox();
            _chkOverwrite.AutoSize = true;
            _chkOverwrite.Text = "기존 PDF 덮어쓰기";
            _chkOverwrite.Location = new Point(760, 13);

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

            _optionsPanel.Controls.Add(_presetGroup);
            _optionsPanel.Controls.Add(_chkBookmarks);
            _optionsPanel.Controls.Add(_chkOverwrite);
            _optionsPanel.Controls.Add(_outputGroup);
            _optionsPanel.Controls.Add(_presetDescLabel);
            _optionsPanel.Resize += delegate(object sender, EventArgs e)
            {
                LayoutOptionsRow();
            };

            // 대기열 표
            _listHostPanel = new Panel();
            _listHostPanel.Dock = DockStyle.Fill;
            _listHostPanel.BackColor = ColorBg;
            _listHostPanel.Padding = new Padding(16, 10, 16, 10);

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
            _emptyHintLabel.Text = "변환할 문서(.docx, .doc, .rtf, .xlsx, .xls, .pptx, .ppt, .out, .txt) 또는 폴더를 끌어다 놓거나 상단에서 추가하십시오.";
            _emptyHintLabel.ForeColor = ColorTextSecondary;
            _emptyHintLabel.BackColor = ColorBg;
            _emptyHintLabel.TextAlign = ContentAlignment.MiddleCenter;
            _emptyHintLabel.AutoSize = false;
            _emptyHintLabel.AllowDrop = true;
            _emptyHintLabel.Font = new Font("Malgun Gothic", 9.8f, FontStyle.Regular);

            _listHostPanel.Controls.Add(_listView);
            _listHostPanel.Controls.Add(_emptyHintLabel);
            _emptyHintLabel.BringToFront();
            _listHostPanel.Resize += delegate(object sender, EventArgs e)
            {
                AdjustListLayout();
            };

            host.Controls.Add(_listHostPanel);
            host.Controls.Add(_optionsPanel);
            host.Controls.Add(_toolbarPanel);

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
            _versionBadge.Location = new Point(_titleLabel.Right + 8, 16);
            if (_brandSubLabel != null)
            {
                _brandSubLabel.Location = new Point(_versionBadge.Right + 10, 18);
            }
            int minRightLeft = (_brandSubLabel != null ? _brandSubLabel.Right : _versionBadge.Right) + 16;
            _wordStatusBadge.Location = new Point(
                Math.Max(minRightLeft, _headerPanel.ClientSize.Width - _wordStatusBadge.Width - 16),
                15);
        }

        private void RepositionBrandStatusBar()
        {
            if (_brandStatusBar == null || _brandStatusRight == null)
            {
                return;
            }
            int y = Math.Max(4, (_brandStatusBar.ClientSize.Height - _brandStatusRight.Height) / 2);
            if (_brandStatusLeft != null)
            {
                int leftY = Math.Max(4, (_brandStatusBar.ClientSize.Height - _brandStatusLeft.Height) / 2);
                _brandStatusLeft.Location = new Point(16, leftY);
            }
            int minX = (_brandStatusLeft != null) ? (_brandStatusLeft.Right + 16) : 16;
            _brandStatusRight.Location = new Point(
                Math.Max(minX, _brandStatusBar.ClientSize.Width - _brandStatusRight.Width - 16),
                y);
        }

        private void AdjustListLayout()
        {
            if (_listView == null || _emptyHintLabel == null)
            {
                return;
            }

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
                case ConversionPreset.Standard:
                    _rbStandard.Checked = true;
                    break;
                case ConversionPreset.HighQuality:
                    _rbHighQuality.Checked = true;
                    break;
                default:
                    _rbUltraLight.Checked = true;
                    break;
            }

            _chkBookmarks.Checked = _settings.IncludeBookmarks;
            _chkOverwrite.Checked = _settings.OverwriteExisting;
            _rbCustomFolder.Checked = _settings.UseCustomOutputDir;
            _rbSameFolder.Checked = !_settings.UseCustomOutputDir;
            _txtCustomFolder.Text = _settings.CustomOutputDir ?? string.Empty;

            UpdatePresetDescription();
        }

        private void WireShellAndDocEvents()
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
                if (_isHomeView)
                {
                    RouteDroppedFilesFromHome(dropped);
                }
                else
                {
                    RouteDroppedPathsToActiveTab(dropped);
                }
            }
        }

        private void RouteDroppedPathsToActiveTab(string[] dropped)
        {
            switch (_activeTab)
            {
                case TabDocToPdf:
                    AddInputPaths(dropped);
                    break;
                case TabImageToPdf:
                    AddImagePaths(dropped);
                    break;
                case TabPdfMerge:
                    AddMergePdfPaths(dropped);
                    break;
                case TabPdfSplit:
                    SetSplitPdfFromPaths(dropped);
                    break;
                case TabPdfCompress:
                    AddCompressPdfPaths(dropped);
                    break;
                case TabPdfToImage:
                    AddPdfToImgPaths(dropped);
                    break;
            }
        }

        private void HandleAddFilesClick(object sender, EventArgs e)
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "변환할 문서 선택";
                dlg.Filter = "지원 문서 (*.docx;*.doc;*.rtf;*.xlsx;*.xls;*.pptx;*.ppt;*.out;*.txt)|*.docx;*.doc;*.rtf;*.xlsx;*.xls;*.pptx;*.ppt;*.out;*.txt|Word 문서 (*.docx;*.doc;*.rtf)|*.docx;*.doc;*.rtf|Excel 문서 (*.xlsx;*.xls)|*.xlsx;*.xls|PowerPoint 문서 (*.pptx;*.ppt)|*.pptx;*.ppt|텍스트 보고서 (*.out;*.txt)|*.out;*.txt|모든 파일 (*.*)|*.*";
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
                dlg.Description = "변환할 문서가 들어 있는 폴더를 선택하십시오. (하위 폴더 포함)";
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
            string selected = BrowseForFolder(_txtCustomFolder.Text, "PDF 파일을 저장할 폴더를 선택하십시오.");
            if (!string.IsNullOrEmpty(selected))
            {
                _txtCustomFolder.Text = selected;
                _rbCustomFolder.Checked = true;
                SaveCurrentSettings();
                UpdateUiState();
            }
        }

        private string BrowseForFolder(string currentPath, string description)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = description;
                dlg.ShowNewFolderButton = true;
                if (!string.IsNullOrEmpty(currentPath) && Directory.Exists(currentPath))
                {
                    dlg.SelectedPath = currentPath;
                }
                if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath))
                {
                    return dlg.SelectedPath;
                }
            }
            return null;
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
            if (_activeTab != TabDocToPdf)
            {
                OpenActivePdfTabOutput();
                return;
            }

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

            OpenExplorerDirOrWarn(targetDir);
        }

        private void OpenExplorerDirOrWarn(string targetDir)
        {
            if (!string.IsNullOrEmpty(targetDir) && Directory.Exists(targetDir))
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
                _summaryLabel.Text = "현재 항목 처리 후 작업을 중지합니다.";
                return;
            }

            if (_activeTab == TabDocToPdf)
            {
                StartDocConversion();
            }
            else
            {
                StartActivePdfTabJob();
            }
        }

        private void StartDocConversion()
        {
            if (_items.Count == 0)
            {
                MessageBox.Show(
                    "변환할 파일이 없습니다. 파일 또는 폴더를 먼저 추가하십시오.",
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            ConversionOptions options = ReadCurrentOptions();

            if (options.Preset != ConversionPreset.UltraLight)
            {
                int largeCount = 0;
                string firstLargeName = null;
                for (int i = 0; i < _items.Count; i++)
                {
                    if (FastDocxPdfEngine.IsLargeFastEligibleDocx(
                        _items[i].SourcePath,
                        FastDocxPdfEngine.LargeDocumentXmlThresholdBytes))
                    {
                        if (firstLargeName == null)
                        {
                            firstLargeName = _items[i].FileName;
                        }
                        largeCount++;
                    }
                }

                if (largeCount > 0)
                {
                    string targetLabel = (largeCount == 1)
                        ? firstLargeName
                        : firstLargeName + " 외 " + (largeCount - 1).ToString() + "건";
                    DialogResult choice = MessageBox.Show(
                        "대용량 텍스트·표 문서(" + targetLabel + ")가 포함되어 있어 MS Word 변환에 수 분 이상 걸릴 수 있습니다.\r\n\r\n"
                        + "초고속 경량 (자체 엔진)으로 전환해 변환하시겠습니까?\r\n"
                        + "· 예: 초고속 경량으로 전환 후 변환\r\n"
                        + "· 아니오: 현재 모드로 그대로 변환",
                        Program.AppName,
                        MessageBoxButtons.YesNoCancel,
                        MessageBoxIcon.Information);

                    if (choice == DialogResult.Cancel)
                    {
                        return;
                    }
                    if (choice == DialogResult.Yes)
                    {
                        _rbUltraLight.Checked = true;
                        options.Preset = ConversionPreset.UltraLight;
                    }
                }
            }

            // 필요한 Office 앱 설치 여부 확인
            bool missingWord = false;
            bool missingExcel = false;
            bool missingPpt = false;
            for (int i = 0; i < _items.Count; i++)
            {
                string src = _items[i].SourcePath;
                if (FileFilterHelper.IsExcelFile(src))
                {
                    if (!_excelInstalled) missingExcel = true;
                }
                else if (FileFilterHelper.IsPowerPointFile(src))
                {
                    if (!_pptInstalled) missingPpt = true;
                }
                else if (!FastTextReportPdfEngine.IsSupportedReportText(src)
                    && !FastDocxPdfEngine.IsEligibleCandidate(src, options))
                {
                    if (!_wordInstalled) missingWord = true;
                }
            }

            if (missingWord || missingExcel || missingPpt)
            {
                List<string> missing = new List<string>();
                if (missingWord) missing.Add("Word");
                if (missingExcel) missing.Add("Excel");
                if (missingPpt) missing.Add("PowerPoint");
                MessageBox.Show(
                    "대기열의 문서를 변환하려면 Microsoft " + string.Join("·", missing.ToArray()) + " 설치가 필요합니다.\r\n설치 여부를 확인한 뒤 다시 시도하십시오.",
                    Program.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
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
            _summaryLabel.Text = "변환 엔진을 준비하고 있습니다.";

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
                    "작업이 진행 중입니다. 현재 항목이 마무리된 뒤 안전하게 중지하고 종료하시겠습니까?",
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
                    "추가할 수 있는 지원 파일(.docx, .doc, .rtf, .xlsx, .xls, .pptx, .ppt, .out, .txt)이 없습니다.",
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
            if (lvi.SubItems.Count > 4)
            {
                lvi.SubItems[4].ForeColor = (status == QueueItemStatus.Completed) ? ColorPrimary : ColorTextSecondary;
            }
        }

        private void LayoutOptionsRow()
        {
            if (_optionsPanel == null || _outputGroup == null || _presetDescLabel == null)
            {
                return;
            }

            if (_presetGroup != null && _lblPreset != null)
            {
                int x = _lblPreset.Right + 10;
                _rbUltraLight.Location = new Point(x, 3);
                x = _rbUltraLight.Right + 12;
                _rbStandard.Location = new Point(x, 3);
                x = _rbStandard.Right + 12;
                _rbHighQuality.Location = new Point(x, 3);
                _presetGroup.Width = _rbHighQuality.Right + 6;

                int chkLeft = _presetGroup.Right + 18;
                _chkBookmarks.Location = new Point(chkLeft, 13);
                _chkOverwrite.Location = new Point(_chkBookmarks.Right + 14, 13);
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
            if (_activeTab != TabDocToPdf)
            {
                return;
            }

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
            if (_btnHome != null)
            {
                _btnHome.Enabled = idle;
            }
            for (int t = 0; t < TabCount; t++)
            {
                _tabButtons[t].Enabled = idle || (t == _activeTab);
            }

            bool hasDocItems = (_items.Count > 0);
            _emptyHintLabel.Visible = !hasDocItems;
            _btnAddFiles.Enabled = idle;
            _btnAddFolder.Enabled = idle;
            _btnRemoveSelected.Enabled = idle && (_listView.SelectedIndices.Count > 0);
            _btnClearList.Enabled = idle && hasDocItems;

            _rbUltraLight.Enabled = idle;
            _rbStandard.Enabled = idle;
            _rbHighQuality.Enabled = idle;
            _chkBookmarks.Enabled = idle;
            _chkOverwrite.Enabled = idle;
            _rbSameFolder.Enabled = idle;
            _rbCustomFolder.Enabled = idle;
            _txtCustomFolder.Enabled = idle && _rbCustomFolder.Checked;
            _btnBrowseFolder.Enabled = idle && _rbCustomFolder.Checked;

            UpdatePdfTabsUiState(idle);

            bool canStart = (_activeTab == TabDocToPdf) ? hasDocItems : CanStartActivePdfTab();
            bool canOpen = (_activeTab == TabDocToPdf)
                ? (hasDocItems || (_rbCustomFolder.Checked && Directory.Exists(_txtCustomFolder.Text)))
                : CanOpenActivePdfTabOutput();

            _btnOpenOutput.Enabled = canOpen;

            if (_isRunning)
            {
                _btnStartStop.Enabled = !_cancelRequested;
                _btnStartStop.Text = _cancelRequested ? "중지 중..." : "중지";
                _btnStartStop.BackColor = ColorDanger;
                _btnStartStop.ForeColor = Color.White;
            }
            else
            {
                _btnStartStop.Enabled = canStart;
                _btnStartStop.Text = TabActionLabels[_activeTab];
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
