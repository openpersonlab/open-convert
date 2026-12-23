using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace OpenConvert
{
    public sealed partial class MainForm
    {
        private sealed class SimpleFileItem
        {
            public string SourcePath;
            public string FileName;
            public long Size;
            public int PageCount;
            public string Status = "대기";
            public string OutputPath = string.Empty;
            public long OutputSize;
            public long ElapsedMs;
            public int CreatedCount;
            public string Note = string.Empty;

            public SimpleFileItem(string path)
            {
                SourcePath = path;
                FileName = Path.GetFileName(path);
                try { Size = File.Exists(path) ? new FileInfo(path).Length : 0; }
                catch { Size = 0; }
            }
        }

        // 탭 1: 이미지 -> PDF
        private readonly List<SimpleFileItem> _imgItems = new List<SimpleFileItem>();
        private DoubleBufferedListView _imgList;
        private Label _imgEmptyLabel;
        private Button _btnImgAdd, _btnImgAddFolder, _btnImgUp, _btnImgDown, _btnImgRemove, _btnImgClear;
        private RadioButton _rbImgMerge, _rbImgSingle;
        private ComboBox _cmbImgPaper, _cmbImgOrient, _cmbImgMargin;
        private RadioButton _rbImgSameDir, _rbImgCustomDir;
        private TextBox _txtImgCustomDir;
        private Button _btnImgBrowseDir;
        private CheckBox _chkImgOverwrite;
        private string _imgLastOutput = string.Empty;

        // 탭 2: PDF 합치기
        private readonly List<SimpleFileItem> _mergeItems = new List<SimpleFileItem>();
        private DoubleBufferedListView _mergeList;
        private Label _mergeEmptyLabel;
        private Button _btnMergeAdd, _btnMergeAddFolder, _btnMergeUp, _btnMergeDown, _btnMergeRemove, _btnMergeClear;
        private TextBox _txtMergeFileName;
        private Label _lblMergeTotalPages;
        private RadioButton _rbMergeSameDir, _rbMergeCustomDir;
        private TextBox _txtMergeCustomDir;
        private Button _btnMergeBrowseDir;
        private CheckBox _chkMergeOverwrite;
        private string _mergeLastOutput = string.Empty;

        // 탭 3: PDF 분할
        private string _splitSourcePath = string.Empty;
        private int _splitTotalPages;
        private Button _btnSplitSelect;
        private TextBox _txtSplitSource;
        private Label _lblSplitInfo;
        private RadioButton _rbSplitRange, _rbSplitPerPage, _rbSplitEveryN;
        private TextBox _txtSplitRange;
        private NumericUpDown _numSplitEveryN;
        private ComboBox _cmbSplitRotate;
        private RadioButton _rbSplitSameDir, _rbSplitCustomDir;
        private TextBox _txtSplitCustomDir;
        private Button _btnSplitBrowseDir;
        private CheckBox _chkSplitOverwrite;
        private DoubleBufferedListView _splitResultList;
        private Label _splitEmptyLabel;
        private string _splitLastOutput = string.Empty;

        // 탭 4: PDF 압축
        private readonly List<SimpleFileItem> _compItems = new List<SimpleFileItem>();
        private DoubleBufferedListView _compList;
        private Label _compEmptyLabel;
        private Button _btnCompAdd, _btnCompAddFolder, _btnCompRemove, _btnCompClear;
        private RadioButton _rbCompStandard, _rbCompStrong;
        private RadioButton _rbCompSameDir, _rbCompCustomDir;
        private TextBox _txtCompCustomDir;
        private Button _btnCompBrowseDir;
        private CheckBox _chkCompOverwrite;
        private string _compLastOutput = string.Empty;

        // 탭 5: PDF -> JPG
        private readonly List<SimpleFileItem> _p2iItems = new List<SimpleFileItem>();
        private DoubleBufferedListView _p2iList;
        private Label _p2iEmptyLabel;
        private Button _btnP2iAdd, _btnP2iAddFolder, _btnP2iRemove, _btnP2iClear;
        private ComboBox _cmbP2iDpi, _cmbP2iFormat;
        private TextBox _txtP2iRange;
        private CheckBox _chkP2iSubfolder, _chkP2iOverwrite;
        private RadioButton _rbP2iSameDir, _rbP2iCustomDir;
        private TextBox _txtP2iCustomDir;
        private Button _btnP2iBrowseDir;
        private string _p2iLastOutput = string.Empty;

        private void BuildPdfToolTabs()
        {
            BuildImageToPdfTab(_tabPanels[TabImageToPdf]);
            BuildPdfMergeTab(_tabPanels[TabPdfMerge]);
            BuildPdfSplitTab(_tabPanels[TabPdfSplit]);
            BuildPdfCompressTab(_tabPanels[TabPdfCompress]);
            BuildPdfToImageTab(_tabPanels[TabPdfToImage]);
        }

        // ============================================================
        // 탭 1: 이미지 -> PDF
        // ============================================================
        private void BuildImageToPdfTab(Panel host)
        {
            Panel toolbar = CreateToolbarPanel();
            _btnImgAdd = CreateSecondaryButton("이미지 추가", 96); _btnImgAdd.Location = new Point(16, 8);
            _btnImgAddFolder = CreateSecondaryButton("폴더 추가", 88); _btnImgAddFolder.Location = new Point(120, 8);
            _btnImgUp = CreateSecondaryButton("위로", 58); _btnImgUp.Location = new Point(216, 8);
            _btnImgDown = CreateSecondaryButton("아래로", 66); _btnImgDown.Location = new Point(280, 8);
            _btnImgRemove = CreateSecondaryButton("선택 제거", 88); _btnImgRemove.Location = new Point(354, 8);
            _btnImgClear = CreateSecondaryButton("목록 비우기", 94); _btnImgClear.Location = new Point(450, 8);

            Label hint = CreateToolbarHint("JPG · PNG · BMP · TIF 파일 또는 폴더를 끌어다 놓으십시오.");
            toolbar.Controls.AddRange(new Control[] { _btnImgAdd, _btnImgAddFolder, _btnImgUp, _btnImgDown, _btnImgRemove, _btnImgClear, hint });
            toolbar.Resize += delegate(object s, EventArgs e) { hint.Location = new Point(Math.Max(554, toolbar.ClientSize.Width - hint.Width - 16), 14); };

            Panel opt = CreateOptionsPanel(86);

            Label lOut = CreateBoldLabel("출력", 16, 13);
            _rbImgMerge = new RadioButton(); _rbImgMerge.AutoSize = true; _rbImgMerge.Text = "하나의 PDF로 묶기"; _rbImgMerge.Location = new Point(54, 11); _rbImgMerge.Checked = true;
            _rbImgSingle = new RadioButton(); _rbImgSingle.AutoSize = true; _rbImgSingle.Text = "이미지별 개별 PDF"; _rbImgSingle.Location = new Point(196, 11);

            Label lPaper = CreateBoldLabel("용지", 344, 13);
            _cmbImgPaper = CreateDropDown(384, 9, 132, new string[] { "A4 맞춤", "이미지 원본 크기" });

            Label lOrient = CreateBoldLabel("방향", 530, 13);
            _cmbImgOrient = CreateDropDown(570, 9, 86, new string[] { "자동", "세로", "가로" });

            Label lMargin = CreateBoldLabel("여백", 670, 13);
            _cmbImgMargin = CreateDropDown(710, 9, 82, new string[] { "보통", "없음" });

            Label lDir = CreateBoldLabel("저장 위치", 16, 51);
            _rbImgSameDir = new RadioButton(); _rbImgSameDir.AutoSize = true; _rbImgSameDir.Text = "원본과 같은 폴더"; _rbImgSameDir.Location = new Point(92, 49); _rbImgSameDir.Checked = true;
            _rbImgCustomDir = new RadioButton(); _rbImgCustomDir.AutoSize = true; _rbImgCustomDir.Text = "지정 폴더"; _rbImgCustomDir.Location = new Point(236, 49);
            _txtImgCustomDir = CreateReadOnlyTextBox(326, 48, 250);
            _btnImgBrowseDir = CreateSecondaryButton("폴더 선택", 84); _btnImgBrowseDir.Height = 25; _btnImgBrowseDir.Location = new Point(584, 47);
            _chkImgOverwrite = new CheckBox(); _chkImgOverwrite.AutoSize = true; _chkImgOverwrite.Text = "기존 PDF 덮어쓰기"; _chkImgOverwrite.Location = new Point(686, 50);

            opt.Controls.AddRange(new Control[]
            {
                lOut, _rbImgMerge, _rbImgSingle, lPaper, _cmbImgPaper, lOrient, _cmbImgOrient, lMargin, _cmbImgMargin,
                lDir, _rbImgSameDir, _rbImgCustomDir, _txtImgCustomDir, _btnImgBrowseDir, _chkImgOverwrite
            });

            Panel listHost = CreateListHostPanel(out _imgList, out _imgEmptyLabel, "변환할 이미지(.jpg, .png, .bmp, .tif) 또는 폴더를 끌어다 놓거나 상단에서 추가하십시오.");
            _imgList.Columns.Add("파일명", 320, HorizontalAlignment.Left);
            _imgList.Columns.Add("크기", 100, HorizontalAlignment.Right);
            _imgList.Columns.Add("상태", 90, HorizontalAlignment.Center);
            _imgList.Columns.Add("비고", 420, HorizontalAlignment.Left);

            host.Controls.Add(listHost);
            host.Controls.Add(opt);
            host.Controls.Add(toolbar);

            // 이벤트 연결
            _imgList.DragEnter += HandleDragEnter; _imgList.DragDrop += HandleDragDrop;
            _imgEmptyLabel.DragEnter += HandleDragEnter; _imgEmptyLabel.DragDrop += HandleDragDrop;
            _imgList.SelectedIndexChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _imgList.DoubleClick += delegate(object s, EventArgs e)
            {
                if (!string.IsNullOrEmpty(_imgLastOutput) && File.Exists(_imgLastOutput)) OpenInExplorerSelect(_imgLastOutput);
            };

            _btnImgAdd.Click += delegate(object s, EventArgs e)
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "이미지 선택";
                    dlg.Filter = "이미지 파일 (*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff)|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff|모든 파일 (*.*)|*.*";
                    dlg.Multiselect = true;
                    if (dlg.ShowDialog(this) == DialogResult.OK) AddImagePaths(dlg.FileNames);
                }
            };
            _btnImgAddFolder.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(string.Empty, "이미지가 들어 있는 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) AddImagePaths(new string[] { dir });
            };
            _btnImgUp.Click += delegate(object s, EventArgs e) { MoveSelectedSimpleItem(_imgItems, _imgList, -1, SyncImageRow); };
            _btnImgDown.Click += delegate(object s, EventArgs e) { MoveSelectedSimpleItem(_imgItems, _imgList, +1, SyncImageRow); };
            _btnImgRemove.Click += delegate(object s, EventArgs e) { RemoveSelectedSimpleItems(_imgItems, _imgList); RefreshPdfTabFooter(); UpdateUiState(); };
            _btnImgClear.Click += delegate(object s, EventArgs e) { _imgItems.Clear(); _imgList.Items.Clear(); RefreshPdfTabFooter(); UpdateUiState(); };
            _cmbImgPaper.SelectedIndexChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbImgSameDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbImgCustomDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _btnImgBrowseDir.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(_txtImgCustomDir.Text, "PDF를 저장할 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) { _txtImgCustomDir.Text = dir; _rbImgCustomDir.Checked = true; UpdateUiState(); }
            };
        }

        // ============================================================
        // 탭 2: PDF 합치기
        // ============================================================
        private void BuildPdfMergeTab(Panel host)
        {
            Panel toolbar = CreateToolbarPanel();
            _btnMergeAdd = CreateSecondaryButton("PDF 추가", 90); _btnMergeAdd.Location = new Point(16, 8);
            _btnMergeAddFolder = CreateSecondaryButton("폴더 추가", 88); _btnMergeAddFolder.Location = new Point(114, 8);
            _btnMergeUp = CreateSecondaryButton("위로", 58); _btnMergeUp.Location = new Point(210, 8);
            _btnMergeDown = CreateSecondaryButton("아래로", 66); _btnMergeDown.Location = new Point(274, 8);
            _btnMergeRemove = CreateSecondaryButton("선택 제거", 88); _btnMergeRemove.Location = new Point(348, 8);
            _btnMergeClear = CreateSecondaryButton("목록 비우기", 94); _btnMergeClear.Location = new Point(444, 8);

            Label hint = CreateToolbarHint("합칠 PDF 파일 여러 개를 끌어다 놓고 순서를 조정하십시오.");
            toolbar.Controls.AddRange(new Control[] { _btnMergeAdd, _btnMergeAddFolder, _btnMergeUp, _btnMergeDown, _btnMergeRemove, _btnMergeClear, hint });
            toolbar.Resize += delegate(object s, EventArgs e) { hint.Location = new Point(Math.Max(548, toolbar.ClientSize.Width - hint.Width - 16), 14); };

            Panel opt = CreateOptionsPanel(86);

            Label lName = CreateBoldLabel("저장 파일명", 16, 13);
            _txtMergeFileName = new TextBox();
            _txtMergeFileName.BorderStyle = BorderStyle.FixedSingle;
            _txtMergeFileName.Location = new Point(100, 10);
            _txtMergeFileName.Size = new Size(250, 24);
            _txtMergeFileName.Text = "병합_결과.pdf";

            _chkMergeOverwrite = new CheckBox();
            _chkMergeOverwrite.AutoSize = true;
            _chkMergeOverwrite.Text = "기존 PDF 덮어쓰기";
            _chkMergeOverwrite.Location = new Point(370, 12);

            _lblMergeTotalPages = new Label();
            _lblMergeTotalPages.AutoSize = true;
            _lblMergeTotalPages.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            _lblMergeTotalPages.ForeColor = ColorPrimary;
            _lblMergeTotalPages.Text = "총 0개 파일 · 0페이지";
            _lblMergeTotalPages.Location = new Point(540, 13);

            Label lDir = CreateBoldLabel("저장 위치", 16, 51);
            _rbMergeSameDir = new RadioButton(); _rbMergeSameDir.AutoSize = true; _rbMergeSameDir.Text = "첫 파일과 같은 폴더"; _rbMergeSameDir.Location = new Point(92, 49); _rbMergeSameDir.Checked = true;
            _rbMergeCustomDir = new RadioButton(); _rbMergeCustomDir.AutoSize = true; _rbMergeCustomDir.Text = "지정 폴더"; _rbMergeCustomDir.Location = new Point(248, 49);
            _txtMergeCustomDir = CreateReadOnlyTextBox(338, 48, 280);
            _btnMergeBrowseDir = CreateSecondaryButton("폴더 선택", 84); _btnMergeBrowseDir.Height = 25; _btnMergeBrowseDir.Location = new Point(626, 47);

            opt.Controls.AddRange(new Control[]
            {
                lName, _txtMergeFileName, _chkMergeOverwrite, _lblMergeTotalPages,
                lDir, _rbMergeSameDir, _rbMergeCustomDir, _txtMergeCustomDir, _btnMergeBrowseDir
            });

            Panel listHost = CreateListHostPanel(out _mergeList, out _mergeEmptyLabel, "합칠 PDF 파일 여러 개를 끌어다 놓거나 상단에서 추가하십시오.");
            _mergeList.Columns.Add("파일명", 330, HorizontalAlignment.Left);
            _mergeList.Columns.Add("페이지 수", 90, HorizontalAlignment.Right);
            _mergeList.Columns.Add("크기", 100, HorizontalAlignment.Right);
            _mergeList.Columns.Add("상태", 90, HorizontalAlignment.Center);
            _mergeList.Columns.Add("비고", 320, HorizontalAlignment.Left);

            host.Controls.Add(listHost);
            host.Controls.Add(opt);
            host.Controls.Add(toolbar);

            _mergeList.DragEnter += HandleDragEnter; _mergeList.DragDrop += HandleDragDrop;
            _mergeEmptyLabel.DragEnter += HandleDragEnter; _mergeEmptyLabel.DragDrop += HandleDragDrop;
            _mergeList.SelectedIndexChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _mergeList.DoubleClick += delegate(object s, EventArgs e)
            {
                if (!string.IsNullOrEmpty(_mergeLastOutput) && File.Exists(_mergeLastOutput)) OpenInExplorerSelect(_mergeLastOutput);
            };

            _btnMergeAdd.Click += delegate(object s, EventArgs e)
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "합칠 PDF 선택";
                    dlg.Filter = "PDF 파일 (*.pdf)|*.pdf|모든 파일 (*.*)|*.*";
                    dlg.Multiselect = true;
                    if (dlg.ShowDialog(this) == DialogResult.OK) AddMergePdfPaths(dlg.FileNames);
                }
            };
            _btnMergeAddFolder.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(string.Empty, "PDF가 들어 있는 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) AddMergePdfPaths(new string[] { dir });
            };
            _btnMergeUp.Click += delegate(object s, EventArgs e) { MoveSelectedSimpleItem(_mergeItems, _mergeList, -1, SyncMergeRow); };
            _btnMergeDown.Click += delegate(object s, EventArgs e) { MoveSelectedSimpleItem(_mergeItems, _mergeList, +1, SyncMergeRow); };
            _btnMergeRemove.Click += delegate(object s, EventArgs e) { RemoveSelectedSimpleItems(_mergeItems, _mergeList); UpdateMergePageSummary(); RefreshPdfTabFooter(); UpdateUiState(); };
            _btnMergeClear.Click += delegate(object s, EventArgs e) { _mergeItems.Clear(); _mergeList.Items.Clear(); UpdateMergePageSummary(); RefreshPdfTabFooter(); UpdateUiState(); };
            _rbMergeSameDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbMergeCustomDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _btnMergeBrowseDir.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(_txtMergeCustomDir.Text, "병합된 PDF를 저장할 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) { _txtMergeCustomDir.Text = dir; _rbMergeCustomDir.Checked = true; UpdateUiState(); }
            };
        }

        // ============================================================
        // 탭 3: PDF 분할
        // ============================================================
        private void BuildPdfSplitTab(Panel host)
        {
            Panel fileBar = CreateToolbarPanel();
            _btnSplitSelect = CreateSecondaryButton("PDF 선택", 94);
            _btnSplitSelect.Location = new Point(16, 8);

            _txtSplitSource = CreateReadOnlyTextBox(118, 11, 560);
            _txtSplitSource.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            _lblSplitInfo = new Label();
            _lblSplitInfo.AutoSize = true;
            _lblSplitInfo.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            _lblSplitInfo.ForeColor = ColorPrimary;
            _lblSplitInfo.Text = "선택된 PDF 없음";
            _lblSplitInfo.Anchor = AnchorStyles.Top | AnchorStyles.Right;

            fileBar.Controls.AddRange(new Control[] { _btnSplitSelect, _txtSplitSource, _lblSplitInfo });
            fileBar.Resize += delegate(object s, EventArgs e)
            {
                int w = fileBar.ClientSize.Width;
                _lblSplitInfo.Location = new Point(Math.Max(420, w - _lblSplitInfo.Width - 16), 14);
                _txtSplitSource.Width = Math.Max(220, _lblSplitInfo.Left - _txtSplitSource.Left - 14);
            };

            Panel opt = CreateOptionsPanel(118);

            Label lMode = CreateBoldLabel("분할 방식", 16, 13);
            _rbSplitRange = new RadioButton(); _rbSplitRange.AutoSize = true; _rbSplitRange.Text = "원하는 페이지 추출"; _rbSplitRange.Location = new Point(92, 11); _rbSplitRange.Checked = true;
            _txtSplitRange = new TextBox(); _txtSplitRange.BorderStyle = BorderStyle.FixedSingle; _txtSplitRange.Location = new Point(242, 10); _txtSplitRange.Size = new Size(180, 24); _txtSplitRange.Text = "1-3";

            _rbSplitPerPage = new RadioButton(); _rbSplitPerPage.AutoSize = true; _rbSplitPerPage.Text = "페이지별 개별 파일"; _rbSplitPerPage.Location = new Point(440, 11);

            _rbSplitEveryN = new RadioButton(); _rbSplitEveryN.AutoSize = true; _rbSplitEveryN.Text = "N페이지씩 분할"; _rbSplitEveryN.Location = new Point(594, 11);
            _numSplitEveryN = new NumericUpDown(); _numSplitEveryN.Minimum = 1; _numSplitEveryN.Maximum = 9999; _numSplitEveryN.Value = 5; _numSplitEveryN.Location = new Point(718, 10); _numSplitEveryN.Size = new Size(64, 24);
            Label lUnit = new Label(); lUnit.AutoSize = true; lUnit.Text = "페이지"; lUnit.Location = new Point(788, 13); lUnit.ForeColor = ColorTextSecondary;

            Label lRot = CreateBoldLabel("페이지 회전", 16, 48);
            _cmbSplitRotate = CreateDropDown(102, 44, 148, new string[] { "회전 안 함", "시계 90°", "180°", "반시계 90°" });

            Label lRangeHint = new Label();
            lRangeHint.AutoSize = true;
            lRangeHint.Text = "범위 예: 1-3, 5, 8-10";
            lRangeHint.ForeColor = ColorTextSecondary;
            lRangeHint.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Regular);
            lRangeHint.Location = new Point(268, 49);

            _chkSplitOverwrite = new CheckBox(); _chkSplitOverwrite.AutoSize = true; _chkSplitOverwrite.Text = "기존 PDF 덮어쓰기"; _chkSplitOverwrite.Location = new Point(440, 48);

            Label lDir = CreateBoldLabel("저장 위치", 16, 84);
            _rbSplitSameDir = new RadioButton(); _rbSplitSameDir.AutoSize = true; _rbSplitSameDir.Text = "원본과 같은 폴더"; _rbSplitSameDir.Location = new Point(92, 82); _rbSplitSameDir.Checked = true;
            _rbSplitCustomDir = new RadioButton(); _rbSplitCustomDir.AutoSize = true; _rbSplitCustomDir.Text = "지정 폴더"; _rbSplitCustomDir.Location = new Point(236, 82);
            _txtSplitCustomDir = CreateReadOnlyTextBox(326, 81, 280);
            _btnSplitBrowseDir = CreateSecondaryButton("폴더 선택", 84); _btnSplitBrowseDir.Height = 25; _btnSplitBrowseDir.Location = new Point(614, 80);

            opt.Controls.AddRange(new Control[]
            {
                lMode, _rbSplitRange, _txtSplitRange, _rbSplitPerPage, _rbSplitEveryN, _numSplitEveryN, lUnit,
                lRot, _cmbSplitRotate, lRangeHint, _chkSplitOverwrite,
                lDir, _rbSplitSameDir, _rbSplitCustomDir, _txtSplitCustomDir, _btnSplitBrowseDir
            });

            Panel listHost = CreateListHostPanel(out _splitResultList, out _splitEmptyLabel, "분할할 PDF 파일 1개를 끌어다 놓거나 상단의 [PDF 선택]으로 불러오십시오.");
            _splitResultList.Columns.Add("생성된 파일명", 320, HorizontalAlignment.Left);
            _splitResultList.Columns.Add("크기", 100, HorizontalAlignment.Right);
            _splitResultList.Columns.Add("상태", 80, HorizontalAlignment.Center);
            _splitResultList.Columns.Add("저장 경로", 430, HorizontalAlignment.Left);

            host.Controls.Add(listHost);
            host.Controls.Add(opt);
            host.Controls.Add(fileBar);

            _splitResultList.DragEnter += HandleDragEnter; _splitResultList.DragDrop += HandleDragDrop;
            _splitEmptyLabel.DragEnter += HandleDragEnter; _splitEmptyLabel.DragDrop += HandleDragDrop;
            _splitResultList.DoubleClick += delegate(object s, EventArgs e)
            {
                if (_splitResultList.SelectedItems.Count == 1)
                {
                    string p = _splitResultList.SelectedItems[0].SubItems[3].Text;
                    if (File.Exists(p)) OpenInExplorerSelect(p);
                }
            };

            _btnSplitSelect.Click += delegate(object s, EventArgs e)
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "분할할 PDF 선택";
                    dlg.Filter = "PDF 파일 (*.pdf)|*.pdf|모든 파일 (*.*)|*.*";
                    dlg.Multiselect = false;
                    if (dlg.ShowDialog(this) == DialogResult.OK) SetSplitPdfFromPaths(new string[] { dlg.FileName });
                }
            };
            _rbSplitRange.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbSplitPerPage.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbSplitEveryN.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbSplitSameDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbSplitCustomDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _btnSplitBrowseDir.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(_txtSplitCustomDir.Text, "분할된 PDF를 저장할 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) { _txtSplitCustomDir.Text = dir; _rbSplitCustomDir.Checked = true; UpdateUiState(); }
            };
        }

        // ============================================================
        // 탭 4: PDF 압축
        // ============================================================
        private void BuildPdfCompressTab(Panel host)
        {
            Panel toolbar = CreateToolbarPanel();
            _btnCompAdd = CreateSecondaryButton("PDF 추가", 90); _btnCompAdd.Location = new Point(16, 8);
            _btnCompAddFolder = CreateSecondaryButton("폴더 추가", 88); _btnCompAddFolder.Location = new Point(114, 8);
            _btnCompRemove = CreateSecondaryButton("선택 제거", 88); _btnCompRemove.Location = new Point(210, 8);
            _btnCompClear = CreateSecondaryButton("목록 비우기", 94); _btnCompClear.Location = new Point(306, 8);

            Label hint = CreateToolbarHint("압축할 PDF 파일 여러 개 또는 폴더를 끌어다 놓으십시오.");
            toolbar.Controls.AddRange(new Control[] { _btnCompAdd, _btnCompAddFolder, _btnCompRemove, _btnCompClear, hint });
            toolbar.Resize += delegate(object s, EventArgs e) { hint.Location = new Point(Math.Max(416, toolbar.ClientSize.Width - hint.Width - 16), 14); };

            Panel opt = CreateOptionsPanel(106);

            Label lMode = CreateBoldLabel("압축 모드", 16, 13);
            _rbCompStandard = new RadioButton(); _rbCompStandard.AutoSize = true; _rbCompStandard.Text = "표준 압축 (150 DPI · 권장)"; _rbCompStandard.Location = new Point(92, 11); _rbCompStandard.Checked = true;
            _rbCompStrong = new RadioButton(); _rbCompStrong.AutoSize = true; _rbCompStrong.Text = "강력 압축 (110 DPI · 초경량)"; _rbCompStrong.Location = new Point(296, 11);
            _chkCompOverwrite = new CheckBox(); _chkCompOverwrite.AutoSize = true; _chkCompOverwrite.Text = "기존 PDF 덮어쓰기"; _chkCompOverwrite.Location = new Point(512, 12);

            Label lDir = CreateBoldLabel("저장 위치", 16, 48);
            _rbCompSameDir = new RadioButton(); _rbCompSameDir.AutoSize = true; _rbCompSameDir.Text = "원본과 같은 폴더"; _rbCompSameDir.Location = new Point(92, 46); _rbCompSameDir.Checked = true;
            _rbCompCustomDir = new RadioButton(); _rbCompCustomDir.AutoSize = true; _rbCompCustomDir.Text = "지정 폴더"; _rbCompCustomDir.Location = new Point(236, 46);
            _txtCompCustomDir = CreateReadOnlyTextBox(326, 45, 280);
            _btnCompBrowseDir = CreateSecondaryButton("폴더 선택", 84); _btnCompBrowseDir.Height = 25; _btnCompBrowseDir.Location = new Point(614, 44);

            Label lNotice = new Label();
            lNotice.AutoSize = true;
            lNotice.Text = "안내: 페이지 재렌더링 압축 방식이므로 텍스트 선택이 이미지화될 수 있습니다. 압축 후 원본보다 커지면 원본을 유지합니다.";
            lNotice.ForeColor = ColorTextSecondary;
            lNotice.Font = new Font("Malgun Gothic", 8.4f, FontStyle.Regular);
            lNotice.Location = new Point(16, 80);

            opt.Controls.AddRange(new Control[]
            {
                lMode, _rbCompStandard, _rbCompStrong, _chkCompOverwrite,
                lDir, _rbCompSameDir, _rbCompCustomDir, _txtCompCustomDir, _btnCompBrowseDir, lNotice
            });

            Panel listHost = CreateListHostPanel(out _compList, out _compEmptyLabel, "압축할 PDF 파일 또는 폴더를 끌어다 놓거나 상단에서 추가하십시오.");
            _compList.Columns.Add("파일명", 270, HorizontalAlignment.Left);
            _compList.Columns.Add("원본 크기", 96, HorizontalAlignment.Right);
            _compList.Columns.Add("상태", 82, HorizontalAlignment.Center);
            _compList.Columns.Add("압축 후 크기", 100, HorizontalAlignment.Right);
            _compList.Columns.Add("절감률", 78, HorizontalAlignment.Right);
            _compList.Columns.Add("소요 시간", 86, HorizontalAlignment.Right);
            _compList.Columns.Add("비고", 220, HorizontalAlignment.Left);

            host.Controls.Add(listHost);
            host.Controls.Add(opt);
            host.Controls.Add(toolbar);

            _compList.DragEnter += HandleDragEnter; _compList.DragDrop += HandleDragDrop;
            _compEmptyLabel.DragEnter += HandleDragEnter; _compEmptyLabel.DragDrop += HandleDragDrop;
            _compList.SelectedIndexChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _compList.DoubleClick += delegate(object s, EventArgs e)
            {
                if (_compList.SelectedIndices.Count == 1)
                {
                    int idx = _compList.SelectedIndices[0];
                    if (idx >= 0 && idx < _compItems.Count && File.Exists(_compItems[idx].OutputPath))
                    {
                        OpenInExplorerSelect(_compItems[idx].OutputPath);
                    }
                }
            };

            _btnCompAdd.Click += delegate(object s, EventArgs e)
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "압축할 PDF 선택";
                    dlg.Filter = "PDF 파일 (*.pdf)|*.pdf|모든 파일 (*.*)|*.*";
                    dlg.Multiselect = true;
                    if (dlg.ShowDialog(this) == DialogResult.OK) AddCompressPdfPaths(dlg.FileNames);
                }
            };
            _btnCompAddFolder.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(string.Empty, "압축할 PDF가 들어 있는 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) AddCompressPdfPaths(new string[] { dir });
            };
            _btnCompRemove.Click += delegate(object s, EventArgs e) { RemoveSelectedSimpleItems(_compItems, _compList); RefreshPdfTabFooter(); UpdateUiState(); };
            _btnCompClear.Click += delegate(object s, EventArgs e) { _compItems.Clear(); _compList.Items.Clear(); RefreshPdfTabFooter(); UpdateUiState(); };
            _rbCompSameDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbCompCustomDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _btnCompBrowseDir.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(_txtCompCustomDir.Text, "압축된 PDF를 저장할 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) { _txtCompCustomDir.Text = dir; _rbCompCustomDir.Checked = true; UpdateUiState(); }
            };
        }

        // ============================================================
        // 탭 5: PDF -> JPG
        // ============================================================
        private void BuildPdfToImageTab(Panel host)
        {
            Panel toolbar = CreateToolbarPanel();
            _btnP2iAdd = CreateSecondaryButton("PDF 추가", 90); _btnP2iAdd.Location = new Point(16, 8);
            _btnP2iAddFolder = CreateSecondaryButton("폴더 추가", 88); _btnP2iAddFolder.Location = new Point(114, 8);
            _btnP2iRemove = CreateSecondaryButton("선택 제거", 88); _btnP2iRemove.Location = new Point(210, 8);
            _btnP2iClear = CreateSecondaryButton("목록 비우기", 94); _btnP2iClear.Location = new Point(306, 8);

            Label hint = CreateToolbarHint("이미지로 변환할 PDF 파일 또는 폴더를 끌어다 놓으십시오.");
            toolbar.Controls.AddRange(new Control[] { _btnP2iAdd, _btnP2iAddFolder, _btnP2iRemove, _btnP2iClear, hint });
            toolbar.Resize += delegate(object s, EventArgs e) { hint.Location = new Point(Math.Max(416, toolbar.ClientSize.Width - hint.Width - 16), 14); };

            Panel opt = CreateOptionsPanel(86);

            Label lDpi = CreateBoldLabel("해상도", 16, 13);
            _cmbP2iDpi = CreateDropDown(70, 9, 136, new string[] { "150 DPI 일반", "200 DPI 선명", "300 DPI 고화질" });

            Label lFmt = CreateBoldLabel("형식", 222, 13);
            _cmbP2iFormat = CreateDropDown(262, 9, 76, new string[] { "JPG", "PNG" });

            Label lRng = CreateBoldLabel("페이지 범위", 354, 13);
            _txtP2iRange = new TextBox(); _txtP2iRange.BorderStyle = BorderStyle.FixedSingle; _txtP2iRange.Location = new Point(440, 10); _txtP2iRange.Size = new Size(130, 24);
            Label lRngHint = new Label(); lRngHint.AutoSize = true; lRngHint.Text = "(비우면 전체, 예: 1-5)"; lRngHint.ForeColor = ColorTextSecondary; lRngHint.Font = new Font("Malgun Gothic", 8.4f, FontStyle.Regular); lRngHint.Location = new Point(576, 14);

            _chkP2iSubfolder = new CheckBox(); _chkP2iSubfolder.AutoSize = true; _chkP2iSubfolder.Text = "다중 페이지 하위 폴더 생성"; _chkP2iSubfolder.Checked = true; _chkP2iSubfolder.Location = new Point(734, 12);

            Label lDir = CreateBoldLabel("저장 위치", 16, 51);
            _rbP2iSameDir = new RadioButton(); _rbP2iSameDir.AutoSize = true; _rbP2iSameDir.Text = "원본과 같은 폴더"; _rbP2iSameDir.Location = new Point(92, 49); _rbP2iSameDir.Checked = true;
            _rbP2iCustomDir = new RadioButton(); _rbP2iCustomDir.AutoSize = true; _rbP2iCustomDir.Text = "지정 폴더"; _rbP2iCustomDir.Location = new Point(236, 49);
            _txtP2iCustomDir = CreateReadOnlyTextBox(326, 48, 250);
            _btnP2iBrowseDir = CreateSecondaryButton("폴더 선택", 84); _btnP2iBrowseDir.Height = 25; _btnP2iBrowseDir.Location = new Point(584, 47);
            _chkP2iOverwrite = new CheckBox(); _chkP2iOverwrite.AutoSize = true; _chkP2iOverwrite.Text = "기존 파일 덮어쓰기"; _chkP2iOverwrite.Location = new Point(686, 50);

            opt.Controls.AddRange(new Control[]
            {
                lDpi, _cmbP2iDpi, lFmt, _cmbP2iFormat, lRng, _txtP2iRange, lRngHint, _chkP2iSubfolder,
                lDir, _rbP2iSameDir, _rbP2iCustomDir, _txtP2iCustomDir, _btnP2iBrowseDir, _chkP2iOverwrite
            });

            Panel listHost = CreateListHostPanel(out _p2iList, out _p2iEmptyLabel, "이미지로 변환할 PDF 파일 또는 폴더를 끌어다 놓거나 상단에서 추가하십시오.");
            _p2iList.Columns.Add("파일명", 280, HorizontalAlignment.Left);
            _p2iList.Columns.Add("페이지 수", 86, HorizontalAlignment.Right);
            _p2iList.Columns.Add("원본 크기", 96, HorizontalAlignment.Right);
            _p2iList.Columns.Add("상태", 82, HorizontalAlignment.Center);
            _p2iList.Columns.Add("출력 수", 76, HorizontalAlignment.Right);
            _p2iList.Columns.Add("소요 시간", 86, HorizontalAlignment.Right);
            _p2iList.Columns.Add("비고", 220, HorizontalAlignment.Left);

            host.Controls.Add(listHost);
            host.Controls.Add(opt);
            host.Controls.Add(toolbar);

            _p2iList.DragEnter += HandleDragEnter; _p2iList.DragDrop += HandleDragDrop;
            _p2iEmptyLabel.DragEnter += HandleDragEnter; _p2iEmptyLabel.DragDrop += HandleDragDrop;
            _p2iList.SelectedIndexChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _p2iList.DoubleClick += delegate(object s, EventArgs e)
            {
                if (_p2iList.SelectedIndices.Count == 1)
                {
                    int idx = _p2iList.SelectedIndices[0];
                    if (idx >= 0 && idx < _p2iItems.Count && File.Exists(_p2iItems[idx].OutputPath))
                    {
                        OpenInExplorerSelect(_p2iItems[idx].OutputPath);
                    }
                }
            };

            _btnP2iAdd.Click += delegate(object s, EventArgs e)
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "이미지로 변환할 PDF 선택";
                    dlg.Filter = "PDF 파일 (*.pdf)|*.pdf|모든 파일 (*.*)|*.*";
                    dlg.Multiselect = true;
                    if (dlg.ShowDialog(this) == DialogResult.OK) AddPdfToImgPaths(dlg.FileNames);
                }
            };
            _btnP2iAddFolder.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(string.Empty, "PDF가 들어 있는 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) AddPdfToImgPaths(new string[] { dir });
            };
            _btnP2iRemove.Click += delegate(object s, EventArgs e) { RemoveSelectedSimpleItems(_p2iItems, _p2iList); RefreshPdfTabFooter(); UpdateUiState(); };
            _btnP2iClear.Click += delegate(object s, EventArgs e) { _p2iItems.Clear(); _p2iList.Items.Clear(); RefreshPdfTabFooter(); UpdateUiState(); };
            _rbP2iSameDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _rbP2iCustomDir.CheckedChanged += delegate(object s, EventArgs e) { UpdateUiState(); };
            _btnP2iBrowseDir.Click += delegate(object s, EventArgs e)
            {
                string dir = BrowseForFolder(_txtP2iCustomDir.Text, "이미지를 저장할 폴더를 선택하십시오.");
                if (!string.IsNullOrEmpty(dir)) { _txtP2iCustomDir.Text = dir; _rbP2iCustomDir.Checked = true; UpdateUiState(); }
            };
        }

        // ============================================================
        // 공용 UI 팩토리 헬퍼
        // ============================================================
        private Panel CreateToolbarPanel()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Top;
            p.Height = 46;
            p.BackColor = ColorBg;
            p.Padding = new Padding(16, 8, 16, 8);
            return p;
        }

        private Panel CreateOptionsPanel(int height)
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Top;
            p.Height = height;
            p.BackColor = ColorSurface;
            p.Paint += DrawTopAndBottomBorder;
            return p;
        }

        private Label CreateToolbarHint(string text)
        {
            Label lbl = new Label();
            lbl.AutoSize = true;
            lbl.Text = text;
            lbl.ForeColor = ColorTextSecondary;
            lbl.Font = new Font("Malgun Gothic", 8.7f, FontStyle.Regular);
            lbl.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            return lbl;
        }

        private Label CreateBoldLabel(string text, int x, int y)
        {
            Label lbl = new Label();
            lbl.AutoSize = true;
            lbl.Text = text;
            lbl.Font = new Font("Malgun Gothic", 9f, FontStyle.Bold);
            lbl.ForeColor = ColorTextPrimary;
            lbl.Location = new Point(x, y);
            return lbl;
        }

        private ComboBox CreateDropDown(int x, int y, int width, string[] items)
        {
            ComboBox cb = new ComboBox();
            cb.DropDownStyle = ComboBoxStyle.DropDownList;
            cb.Location = new Point(x, y);
            cb.Size = new Size(width, 24);
            cb.Items.AddRange(items);
            if (items.Length > 0) cb.SelectedIndex = 0;
            return cb;
        }

        private TextBox CreateReadOnlyTextBox(int x, int y, int width)
        {
            TextBox tb = new TextBox();
            tb.ReadOnly = true;
            tb.BackColor = ColorBg;
            tb.ForeColor = ColorTextPrimary;
            tb.BorderStyle = BorderStyle.FixedSingle;
            tb.Location = new Point(x, y);
            tb.Size = new Size(width, 24);
            return tb;
        }

        private Panel CreateListHostPanel(out DoubleBufferedListView lv, out Label emptyLabel, string emptyText)
        {
            Panel host = new Panel();
            host.Dock = DockStyle.Fill;
            host.BackColor = ColorBg;
            host.Padding = new Padding(16, 10, 16, 10);

            DoubleBufferedListView list = new DoubleBufferedListView();
            list.Dock = DockStyle.Fill;
            list.View = View.Details;
            list.FullRowSelect = true;
            list.GridLines = true;
            list.HideSelection = false;
            list.MultiSelect = true;
            list.AllowDrop = true;
            list.BackColor = ColorBg;
            list.ForeColor = ColorTextPrimary;
            list.BorderStyle = BorderStyle.FixedSingle;

            Label empty = new Label();
            empty.Text = emptyText;
            empty.ForeColor = ColorTextSecondary;
            empty.BackColor = ColorBg;
            empty.TextAlign = ContentAlignment.MiddleCenter;
            empty.AutoSize = false;
            empty.AllowDrop = true;
            empty.Font = new Font("Malgun Gothic", 9.8f, FontStyle.Regular);

            host.Controls.Add(list);
            host.Controls.Add(empty);
            empty.BringToFront();

            host.Resize += delegate(object s, EventArgs e)
            {
                Rectangle b = list.Bounds;
                empty.SetBounds(b.Left + 8, b.Top + 36, Math.Max(100, b.Width - 16), Math.Max(40, b.Height - 44));
            };

            lv = list;
            emptyLabel = empty;
            return host;
        }

        // ============================================================
        // 파일 추가 · 순서 이동 · 상태 갱신
        // ============================================================
        private void AddImagePaths(IEnumerable<string> inputs)
        {
            List<string> files = FileFilterHelper.CollectFilesByExtensions(inputs, FileFilterHelper.ImageExtensions, true);
            if (files.Count == 0)
            {
                MessageBox.Show("추가할 수 있는 이미지(.jpg, .png, .bmp, .tif)가 없습니다.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _imgList.BeginUpdate();
            for (int i = 0; i < files.Count; i++)
            {
                if (ContainsPath(_imgItems, files[i])) continue;
                SimpleFileItem item = new SimpleFileItem(files[i]);
                _imgItems.Add(item);
                ListViewItem lvi = new ListViewItem(item.FileName);
                lvi.SubItems.Add(FileFilterHelper.FormatBytes(item.Size));
                lvi.SubItems.Add(item.Status);
                lvi.SubItems.Add(string.Empty);
                _imgList.Items.Add(lvi);
            }
            _imgList.EndUpdate();
            RefreshPdfTabFooter();
            UpdateUiState();
        }

        private void SyncImageRow(int idx)
        {
            SimpleFileItem it = _imgItems[idx];
            ListViewItem lvi = _imgList.Items[idx];
            lvi.SubItems[0].Text = it.FileName;
            lvi.SubItems[1].Text = FileFilterHelper.FormatBytes(it.Size);
            lvi.SubItems[2].Text = it.Status;
            lvi.SubItems[3].Text = it.Note ?? string.Empty;
        }

        private void AddMergePdfPaths(IEnumerable<string> inputs)
        {
            List<string> files = FileFilterHelper.CollectFilesByExtensions(inputs, FileFilterHelper.PdfExtensions, true);
            if (files.Count == 0)
            {
                MessageBox.Show("추가할 수 있는 PDF 파일이 없습니다.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _mergeList.BeginUpdate();
            for (int i = 0; i < files.Count; i++)
            {
                if (ContainsPath(_mergeItems, files[i])) continue;
                SimpleFileItem item = new SimpleFileItem(files[i]);
                int pages;
                string err;
                if (PdfiumEngine.TryGetPageCount(files[i], out pages, out err))
                {
                    item.PageCount = pages;
                }
                else
                {
                    item.PageCount = -1;
                    item.Note = err;
                }
                _mergeItems.Add(item);
                ListViewItem lvi = new ListViewItem(item.FileName);
                lvi.SubItems.Add(item.PageCount > 0 ? (item.PageCount.ToString(CultureInfo.InvariantCulture) + "p") : "-");
                lvi.SubItems.Add(FileFilterHelper.FormatBytes(item.Size));
                lvi.SubItems.Add(item.Status);
                lvi.SubItems.Add(item.Note ?? string.Empty);
                _mergeList.Items.Add(lvi);
            }
            _mergeList.EndUpdate();
            UpdateMergePageSummary();
            RefreshPdfTabFooter();
            UpdateUiState();
        }

        private void SyncMergeRow(int idx)
        {
            SimpleFileItem it = _mergeItems[idx];
            ListViewItem lvi = _mergeList.Items[idx];
            lvi.SubItems[0].Text = it.FileName;
            lvi.SubItems[1].Text = it.PageCount > 0 ? (it.PageCount.ToString(CultureInfo.InvariantCulture) + "p") : "-";
            lvi.SubItems[2].Text = FileFilterHelper.FormatBytes(it.Size);
            lvi.SubItems[3].Text = it.Status;
            lvi.SubItems[4].Text = it.Note ?? string.Empty;
        }

        private void UpdateMergePageSummary()
        {
            int totalPages = 0;
            for (int i = 0; i < _mergeItems.Count; i++)
            {
                if (_mergeItems[i].PageCount > 0) totalPages += _mergeItems[i].PageCount;
            }
            _lblMergeTotalPages.Text = "총 " + _mergeItems.Count.ToString(CultureInfo.InvariantCulture)
                + "개 파일 · " + totalPages.ToString(CultureInfo.InvariantCulture) + "페이지";
        }

        private void SetSplitPdfFromPaths(IEnumerable<string> inputs)
        {
            List<string> files = FileFilterHelper.CollectFilesByExtensions(inputs, FileFilterHelper.PdfExtensions, false);
            if (files.Count == 0)
            {
                MessageBox.Show("분할할 PDF 파일을 선택하십시오.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string pdfPath = files[0];
            int pages;
            string err;
            if (!PdfiumEngine.TryGetPageCount(pdfPath, out pages, out err))
            {
                MessageBox.Show("PDF를 열 수 없습니다.\r\n\r\n" + err, Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _splitSourcePath = pdfPath;
            _splitTotalPages = pages;
            _txtSplitSource.Text = pdfPath;
            long len = File.Exists(pdfPath) ? new FileInfo(pdfPath).Length : 0;
            _lblSplitInfo.Text = "총 " + pages.ToString(CultureInfo.InvariantCulture) + "페이지 · " + FileFilterHelper.FormatBytes(len);
            if (string.IsNullOrEmpty(_txtSplitRange.Text.Trim()))
            {
                _txtSplitRange.Text = "1-" + Math.Min(pages, 3).ToString(CultureInfo.InvariantCulture);
            }
            _splitResultList.Items.Clear();
            RefreshPdfTabFooter();
            UpdateUiState();
        }

        private void AddCompressPdfPaths(IEnumerable<string> inputs)
        {
            List<string> files = FileFilterHelper.CollectFilesByExtensions(inputs, FileFilterHelper.PdfExtensions, true);
            if (files.Count == 0)
            {
                MessageBox.Show("추가할 수 있는 PDF 파일이 없습니다.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _compList.BeginUpdate();
            for (int i = 0; i < files.Count; i++)
            {
                if (ContainsPath(_compItems, files[i])) continue;
                SimpleFileItem item = new SimpleFileItem(files[i]);
                _compItems.Add(item);
                ListViewItem lvi = new ListViewItem(item.FileName);
                lvi.SubItems.Add(FileFilterHelper.FormatBytes(item.Size));
                lvi.SubItems.Add(item.Status);
                lvi.SubItems.Add("-");
                lvi.SubItems.Add("-");
                lvi.SubItems.Add("-");
                lvi.SubItems.Add(string.Empty);
                _compList.Items.Add(lvi);
            }
            _compList.EndUpdate();
            RefreshPdfTabFooter();
            UpdateUiState();
        }

        private void SyncCompressRow(int idx)
        {
            SimpleFileItem it = _compItems[idx];
            ListViewItem lvi = _compList.Items[idx];
            lvi.SubItems[0].Text = it.FileName;
            lvi.SubItems[1].Text = FileFilterHelper.FormatBytes(it.Size);
            lvi.SubItems[2].Text = it.Status;
            lvi.SubItems[3].Text = it.OutputSize > 0 ? FileFilterHelper.FormatBytes(it.OutputSize) : "-";
            lvi.SubItems[4].Text = it.OutputSize > 0 ? FileFilterHelper.FormatReduction(it.Size, it.OutputSize) : "-";
            lvi.SubItems[5].Text = it.ElapsedMs > 0 ? FileFilterHelper.FormatDuration(it.ElapsedMs) : "-";
            lvi.SubItems[6].Text = it.Note ?? string.Empty;
        }

        private void AddPdfToImgPaths(IEnumerable<string> inputs)
        {
            List<string> files = FileFilterHelper.CollectFilesByExtensions(inputs, FileFilterHelper.PdfExtensions, true);
            if (files.Count == 0)
            {
                MessageBox.Show("추가할 수 있는 PDF 파일이 없습니다.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _p2iList.BeginUpdate();
            for (int i = 0; i < files.Count; i++)
            {
                if (ContainsPath(_p2iItems, files[i])) continue;
                SimpleFileItem item = new SimpleFileItem(files[i]);
                int pages;
                string err;
                if (PdfiumEngine.TryGetPageCount(files[i], out pages, out err))
                {
                    item.PageCount = pages;
                }
                else
                {
                    item.PageCount = -1;
                    item.Note = err;
                }
                _p2iItems.Add(item);
                ListViewItem lvi = new ListViewItem(item.FileName);
                lvi.SubItems.Add(item.PageCount > 0 ? (item.PageCount.ToString(CultureInfo.InvariantCulture) + "p") : "-");
                lvi.SubItems.Add(FileFilterHelper.FormatBytes(item.Size));
                lvi.SubItems.Add(item.Status);
                lvi.SubItems.Add("-");
                lvi.SubItems.Add("-");
                lvi.SubItems.Add(item.Note ?? string.Empty);
                _p2iList.Items.Add(lvi);
            }
            _p2iList.EndUpdate();
            RefreshPdfTabFooter();
            UpdateUiState();
        }

        private void SyncPdfToImgRow(int idx)
        {
            SimpleFileItem it = _p2iItems[idx];
            ListViewItem lvi = _p2iList.Items[idx];
            lvi.SubItems[0].Text = it.FileName;
            lvi.SubItems[1].Text = it.PageCount > 0 ? (it.PageCount.ToString(CultureInfo.InvariantCulture) + "p") : "-";
            lvi.SubItems[2].Text = FileFilterHelper.FormatBytes(it.Size);
            lvi.SubItems[3].Text = it.Status;
            lvi.SubItems[4].Text = it.CreatedCount > 0 ? (it.CreatedCount.ToString(CultureInfo.InvariantCulture) + "장") : "-";
            lvi.SubItems[5].Text = it.ElapsedMs > 0 ? FileFilterHelper.FormatDuration(it.ElapsedMs) : "-";
            lvi.SubItems[6].Text = it.Note ?? string.Empty;
        }

        private static bool ContainsPath(List<SimpleFileItem> list, string fullPath)
        {
            for (int i = 0; i < list.Count; i++)
            {
                if (string.Equals(list[i].SourcePath, fullPath, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private void MoveSelectedSimpleItem(List<SimpleFileItem> list, ListView lv, int delta, Action<int> syncRow)
        {
            if (_isRunning || lv.SelectedIndices.Count != 1) return;
            int idx = lv.SelectedIndices[0];
            int target = idx + delta;
            if (target < 0 || target >= list.Count) return;

            SimpleFileItem tmp = list[idx];
            list[idx] = list[target];
            list[target] = tmp;

            syncRow(idx);
            syncRow(target);
            lv.SelectedIndices.Clear();
            lv.Items[target].Selected = true;
            lv.Items[target].Focused = true;
            lv.EnsureVisible(target);
        }

        private void RemoveSelectedSimpleItems(List<SimpleFileItem> list, ListView lv)
        {
            if (_isRunning || lv.SelectedIndices.Count == 0) return;
            List<int> indices = new List<int>();
            for (int i = 0; i < lv.SelectedIndices.Count; i++) indices.Add(lv.SelectedIndices[i]);
            indices.Sort();
            lv.BeginUpdate();
            for (int i = indices.Count - 1; i >= 0; i--)
            {
                int idx = indices[i];
                list.RemoveAt(idx);
                lv.Items.RemoveAt(idx);
            }
            lv.EndUpdate();
        }

        // ============================================================
        // 탭 1~5 UI 활성화 · 푸터 갱신 · 결과 폴더 열기
        // ============================================================
        private void UpdatePdfTabsUiState(bool idle)
        {
            // 탭 1: 이미지 -> PDF
            _imgEmptyLabel.Visible = (_imgItems.Count == 0);
            _btnImgAdd.Enabled = idle;
            _btnImgAddFolder.Enabled = idle;
            _btnImgUp.Enabled = idle && _imgList.SelectedIndices.Count == 1 && _imgList.SelectedIndices[0] > 0;
            _btnImgDown.Enabled = idle && _imgList.SelectedIndices.Count == 1 && _imgList.SelectedIndices[0] < _imgItems.Count - 1;
            _btnImgRemove.Enabled = idle && _imgList.SelectedIndices.Count > 0;
            _btnImgClear.Enabled = idle && _imgItems.Count > 0;
            _rbImgMerge.Enabled = idle;
            _rbImgSingle.Enabled = idle;
            _cmbImgPaper.Enabled = idle;
            _cmbImgOrient.Enabled = idle && (_cmbImgPaper.SelectedIndex == 0);
            _cmbImgMargin.Enabled = idle;
            _rbImgSameDir.Enabled = idle;
            _rbImgCustomDir.Enabled = idle;
            _txtImgCustomDir.Enabled = idle && _rbImgCustomDir.Checked;
            _btnImgBrowseDir.Enabled = idle && _rbImgCustomDir.Checked;
            _chkImgOverwrite.Enabled = idle;

            // 탭 2: PDF 합치기
            _mergeEmptyLabel.Visible = (_mergeItems.Count == 0);
            _btnMergeAdd.Enabled = idle;
            _btnMergeAddFolder.Enabled = idle;
            _btnMergeUp.Enabled = idle && _mergeList.SelectedIndices.Count == 1 && _mergeList.SelectedIndices[0] > 0;
            _btnMergeDown.Enabled = idle && _mergeList.SelectedIndices.Count == 1 && _mergeList.SelectedIndices[0] < _mergeItems.Count - 1;
            _btnMergeRemove.Enabled = idle && _mergeList.SelectedIndices.Count > 0;
            _btnMergeClear.Enabled = idle && _mergeItems.Count > 0;
            _txtMergeFileName.Enabled = idle;
            _chkMergeOverwrite.Enabled = idle;
            _rbMergeSameDir.Enabled = idle;
            _rbMergeCustomDir.Enabled = idle;
            _txtMergeCustomDir.Enabled = idle && _rbMergeCustomDir.Checked;
            _btnMergeBrowseDir.Enabled = idle && _rbMergeCustomDir.Checked;

            // 탭 3: PDF 분할
            _splitEmptyLabel.Visible = (_splitResultList.Items.Count == 0);
            _btnSplitSelect.Enabled = idle;
            _rbSplitRange.Enabled = idle;
            _rbSplitPerPage.Enabled = idle;
            _rbSplitEveryN.Enabled = idle;
            _txtSplitRange.Enabled = idle && _rbSplitRange.Checked;
            _numSplitEveryN.Enabled = idle && _rbSplitEveryN.Checked;
            _cmbSplitRotate.Enabled = idle;
            _chkSplitOverwrite.Enabled = idle;
            _rbSplitSameDir.Enabled = idle;
            _rbSplitCustomDir.Enabled = idle;
            _txtSplitCustomDir.Enabled = idle && _rbSplitCustomDir.Checked;
            _btnSplitBrowseDir.Enabled = idle && _rbSplitCustomDir.Checked;

            // 탭 4: PDF 압축
            _compEmptyLabel.Visible = (_compItems.Count == 0);
            _btnCompAdd.Enabled = idle;
            _btnCompAddFolder.Enabled = idle;
            _btnCompRemove.Enabled = idle && _compList.SelectedIndices.Count > 0;
            _btnCompClear.Enabled = idle && _compItems.Count > 0;
            _rbCompStandard.Enabled = idle;
            _rbCompStrong.Enabled = idle;
            _chkCompOverwrite.Enabled = idle;
            _rbCompSameDir.Enabled = idle;
            _rbCompCustomDir.Enabled = idle;
            _txtCompCustomDir.Enabled = idle && _rbCompCustomDir.Checked;
            _btnCompBrowseDir.Enabled = idle && _rbCompCustomDir.Checked;

            // 탭 5: PDF -> JPG
            _p2iEmptyLabel.Visible = (_p2iItems.Count == 0);
            _btnP2iAdd.Enabled = idle;
            _btnP2iAddFolder.Enabled = idle;
            _btnP2iRemove.Enabled = idle && _p2iList.SelectedIndices.Count > 0;
            _btnP2iClear.Enabled = idle && _p2iItems.Count > 0;
            _cmbP2iDpi.Enabled = idle;
            _cmbP2iFormat.Enabled = idle;
            _txtP2iRange.Enabled = idle;
            _chkP2iSubfolder.Enabled = idle;
            _chkP2iOverwrite.Enabled = idle;
            _rbP2iSameDir.Enabled = idle;
            _rbP2iCustomDir.Enabled = idle;
            _txtP2iCustomDir.Enabled = idle && _rbP2iCustomDir.Checked;
            _btnP2iBrowseDir.Enabled = idle && _rbP2iCustomDir.Checked;
        }

        private bool CanStartActivePdfTab()
        {
            switch (_activeTab)
            {
                case TabImageToPdf: return _imgItems.Count > 0;
                case TabPdfMerge: return _mergeItems.Count >= 2;
                case TabPdfSplit: return !string.IsNullOrEmpty(_splitSourcePath) && _splitTotalPages > 0;
                case TabPdfCompress: return _compItems.Count > 0;
                case TabPdfToImage: return _p2iItems.Count > 0;
                default: return false;
            }
        }

        private bool CanOpenActivePdfTabOutput()
        {
            switch (_activeTab)
            {
                case TabImageToPdf: return File.Exists(_imgLastOutput) || _imgItems.Count > 0;
                case TabPdfMerge: return File.Exists(_mergeLastOutput) || _mergeItems.Count > 0;
                case TabPdfSplit: return File.Exists(_splitLastOutput) || !string.IsNullOrEmpty(_splitSourcePath);
                case TabPdfCompress: return File.Exists(_compLastOutput) || _compItems.Count > 0;
                case TabPdfToImage: return File.Exists(_p2iLastOutput) || _p2iItems.Count > 0;
                default: return false;
            }
        }

        private void RefreshPdfTabFooter()
        {
            if (_isRunning) return;
            _progressBar.Minimum = 0;
            _progressBar.Maximum = 1;
            _progressBar.Value = 0;

            switch (_activeTab)
            {
                case TabImageToPdf:
                    _progressCountLabel.Text = _imgItems.Count.ToString() + "건 대기";
                    _summaryLabel.Text = _imgItems.Count > 0
                        ? "이미지 " + _imgItems.Count.ToString() + "건을 PDF로 변환할 준비가 되었습니다."
                        : "변환할 이미지를 추가하십시오.";
                    break;
                case TabPdfMerge:
                    _progressCountLabel.Text = _mergeItems.Count.ToString() + "건 대기";
                    _summaryLabel.Text = _mergeItems.Count >= 2
                        ? _lblMergeTotalPages.Text + "를 1개 PDF로 병합할 준비가 되었습니다."
                        : "합칠 PDF 파일을 2개 이상 추가하십시오.";
                    break;
                case TabPdfSplit:
                    _progressCountLabel.Text = _splitTotalPages > 0 ? (_splitTotalPages.ToString() + "페이지") : "대기";
                    _summaryLabel.Text = !string.IsNullOrEmpty(_splitSourcePath)
                        ? Path.GetFileName(_splitSourcePath) + " (" + _lblSplitInfo.Text + ")"
                        : "분할할 PDF 파일 1개를 선택하십시오.";
                    break;
                case TabPdfCompress:
                    _progressCountLabel.Text = _compItems.Count.ToString() + "건 대기";
                    _summaryLabel.Text = _compItems.Count > 0
                        ? "PDF " + _compItems.Count.ToString() + "건을 압축할 준비가 되었습니다."
                        : "압축할 PDF 파일을 추가하십시오.";
                    break;
                case TabPdfToImage:
                    _progressCountLabel.Text = _p2iItems.Count.ToString() + "건 대기";
                    _summaryLabel.Text = _p2iItems.Count > 0
                        ? "PDF " + _p2iItems.Count.ToString() + "건을 이미지로 변환할 준비가 되었습니다."
                        : "이미지로 변환할 PDF 파일을 추가하십시오.";
                    break;
            }
        }

        private void OpenActivePdfTabOutput()
        {
            string file = null;
            string dir = null;

            switch (_activeTab)
            {
                case TabImageToPdf:
                    file = _imgLastOutput;
                    dir = _rbImgCustomDir.Checked ? _txtImgCustomDir.Text : (_imgItems.Count > 0 ? Path.GetDirectoryName(_imgItems[0].SourcePath) : null);
                    break;
                case TabPdfMerge:
                    file = _mergeLastOutput;
                    dir = _rbMergeCustomDir.Checked ? _txtMergeCustomDir.Text : (_mergeItems.Count > 0 ? Path.GetDirectoryName(_mergeItems[0].SourcePath) : null);
                    break;
                case TabPdfSplit:
                    file = _splitLastOutput;
                    dir = _rbSplitCustomDir.Checked ? _txtSplitCustomDir.Text : (!string.IsNullOrEmpty(_splitSourcePath) ? Path.GetDirectoryName(_splitSourcePath) : null);
                    break;
                case TabPdfCompress:
                    file = _compLastOutput;
                    dir = _rbCompCustomDir.Checked ? _txtCompCustomDir.Text : (_compItems.Count > 0 ? Path.GetDirectoryName(_compItems[0].SourcePath) : null);
                    break;
                case TabPdfToImage:
                    file = _p2iLastOutput;
                    dir = _rbP2iCustomDir.Checked ? _txtP2iCustomDir.Text : (_p2iItems.Count > 0 ? Path.GetDirectoryName(_p2iItems[0].SourcePath) : null);
                    break;
            }

            if (!string.IsNullOrEmpty(file) && File.Exists(file))
            {
                OpenInExplorerSelect(file);
                return;
            }
            OpenExplorerDirOrWarn(dir);
        }

        // ============================================================
        // 탭 1~5 백그라운드 실행 라우터
        // ============================================================
        private void StartActivePdfTabJob()
        {
            switch (_activeTab)
            {
                case TabImageToPdf: StartImageToPdfJob(); break;
                case TabPdfMerge: StartPdfMergeJob(); break;
                case TabPdfSplit: StartPdfSplitJob(); break;
                case TabPdfCompress: StartPdfCompressJob(); break;
                case TabPdfToImage: StartPdfToImageJob(); break;
            }
        }

        private void BeginBackgroundTabJob(string initialStatus, int maxSteps, ThreadStart work)
        {
            _isRunning = true;
            _cancelRequested = false;
            _batchStopwatch = Stopwatch.StartNew();
            _progressBar.Minimum = 0;
            _progressBar.Maximum = Math.Max(1, maxSteps);
            _progressBar.Value = 0;
            _progressCountLabel.Text = "0 / " + maxSteps.ToString();
            _summaryLabel.Text = initialStatus;
            UpdateUiState();

            _workerThread = new Thread(work);
            _workerThread.IsBackground = true;
            _workerThread.Start();
        }

        private void SafeUi(MethodInvoker action)
        {
            if (!IsDisposed && IsHandleCreated)
            {
                BeginInvoke(action);
            }
        }

        private void StartImageToPdfJob()
        {
            if (_rbImgCustomDir.Checked && string.IsNullOrEmpty(_txtImgCustomDir.Text.Trim()))
            {
                MessageBox.Show("저장할 폴더를 선택하십시오.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            ImageToPdfOptions opt = new ImageToPdfOptions();
            opt.OutputMode = _rbImgMerge.Checked ? ImageOutputMode.MergeSinglePdf : ImageOutputMode.PerImagePdf;
            opt.PaperMode = (_cmbImgPaper.SelectedIndex == 1) ? ImagePaperMode.OriginalSize : ImagePaperMode.FitA4;
            opt.OrientationMode = (ImageOrientationMode)Math.Max(0, _cmbImgOrient.SelectedIndex);
            opt.MarginMode = (_cmbImgMargin.SelectedIndex == 1) ? ImageMarginMode.None : ImageMarginMode.Normal;
            opt.OverwriteExisting = _chkImgOverwrite.Checked;
            opt.UseCustomOutputDir = _rbImgCustomDir.Checked;
            opt.CustomOutputDir = _txtImgCustomDir.Text.Trim();
            opt.MergedBaseName = Path.GetFileNameWithoutExtension(_imgItems[0].SourcePath) + "_병합";

            List<string> paths = new List<string>(_imgItems.Count);
            for (int i = 0; i < _imgItems.Count; i++)
            {
                paths.Add(_imgItems[i].SourcePath);
                _imgItems[i].Status = "대기";
                _imgItems[i].Note = string.Empty;
                SyncImageRow(i);
            }

            BeginBackgroundTabJob("이미지를 PDF로 변환하고 있습니다.", paths.Count, delegate()
            {
                ImageBatchResult res = ImagePdfEngine.ConvertImagesToPdf(
                    paths,
                    opt,
                    delegate() { return _cancelRequested; },
                    delegate(int done, int total, string currentName)
                    {
                        SafeUi(delegate()
                        {
                            _progressBar.Maximum = Math.Max(1, total);
                            _progressBar.Value = Math.Min(done, total);
                            _progressCountLabel.Text = done.ToString() + " / " + total.ToString() + " 완료";
                            if (done < _imgItems.Count)
                            {
                                _imgItems[done].Status = "변환 중";
                                SyncImageRow(done);
                            }
                            if (done > 0 && done - 1 < _imgItems.Count && _imgItems[done - 1].Status == "변환 중")
                            {
                                _imgItems[done - 1].Status = "완료";
                                SyncImageRow(done - 1);
                            }
                        });
                    });

                SafeUi(delegate()
                {
                    if (_batchStopwatch != null) _batchStopwatch.Stop();
                    _isRunning = false;
                    _workerThread = null;

                    if (res.Success && res.OutputPaths.Count > 0)
                    {
                        _imgLastOutput = res.OutputPaths[0];
                        for (int i = 0; i < _imgItems.Count; i++)
                        {
                            _imgItems[i].Status = res.Stopped ? "중지됨" : "완료";
                            SyncImageRow(i);
                        }
                        _progressBar.Value = _progressBar.Maximum;
                        _summaryLabel.Text = "PDF " + res.OutputPaths.Count.ToString() + "건 생성 완료 · 출력 "
                            + FileFilterHelper.FormatBytes(res.TotalOutputBytes)
                            + " · 소요 " + FileFilterHelper.FormatDuration(res.ElapsedMs);
                    }
                    else if (res.Stopped)
                    {
                        _summaryLabel.Text = "사용자 요청으로 중지되었습니다.";
                    }
                    else
                    {
                        string msg = res.Errors.Count > 0 ? res.Errors[0] : "이미지 PDF 생성에 실패했습니다.";
                        _summaryLabel.Text = msg;
                        MessageBox.Show(msg, Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }

                    UpdateUiState();
                });
            });
        }

        private void StartPdfMergeJob()
        {
            if (_rbMergeCustomDir.Checked && string.IsNullOrEmpty(_txtMergeCustomDir.Text.Trim()))
            {
                MessageBox.Show("저장할 폴더를 선택하십시오.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string fileName = _txtMergeFileName.Text.Trim();
            if (string.IsNullOrEmpty(fileName)) fileName = "병합_결과.pdf";
            if (!fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) fileName += ".pdf";

            string outDir = _rbMergeCustomDir.Checked
                ? _txtMergeCustomDir.Text.Trim()
                : Path.GetDirectoryName(_mergeItems[0].SourcePath);
            string outputPath = Path.Combine(outDir, fileName);
            bool overwrite = _chkMergeOverwrite.Checked;

            List<string> paths = new List<string>(_mergeItems.Count);
            for (int i = 0; i < _mergeItems.Count; i++)
            {
                paths.Add(_mergeItems[i].SourcePath);
                _mergeItems[i].Status = "대기";
                SyncMergeRow(i);
            }

            BeginBackgroundTabJob("PDF 파일을 병합하고 있습니다.", paths.Count, delegate()
            {
                PdfOperationResult res = PdfiumEngine.MergePdfs(
                    paths,
                    outputPath,
                    overwrite,
                    delegate() { return _cancelRequested; },
                    delegate(int done, int total, string cur)
                    {
                        SafeUi(delegate()
                        {
                            _progressBar.Maximum = Math.Max(1, total);
                            _progressBar.Value = Math.Min(done, total);
                            _progressCountLabel.Text = done.ToString() + " / " + total.ToString() + " 완료";
                            if (done < _mergeItems.Count)
                            {
                                _mergeItems[done].Status = "병합 중";
                                SyncMergeRow(done);
                            }
                            if (done > 0 && done - 1 < _mergeItems.Count && _mergeItems[done - 1].Status == "병합 중")
                            {
                                _mergeItems[done - 1].Status = "완료";
                                SyncMergeRow(done - 1);
                            }
                        });
                    });

                SafeUi(delegate()
                {
                    if (_batchStopwatch != null) _batchStopwatch.Stop();
                    _isRunning = false;
                    _workerThread = null;

                    if (res.Success)
                    {
                        _mergeLastOutput = res.OutputPath;
                        for (int i = 0; i < _mergeItems.Count; i++)
                        {
                            _mergeItems[i].Status = (_mergeItems[i].PageCount < 0) ? "건너뜀" : "완료";
                            SyncMergeRow(i);
                        }
                        _progressBar.Value = _progressBar.Maximum;
                        _summaryLabel.Text = Path.GetFileName(res.OutputPath) + " 생성 완료 ("
                            + res.PageCount.ToString() + "페이지 · " + FileFilterHelper.FormatBytes(res.OutputBytes)
                            + " · " + FileFilterHelper.FormatDuration(res.ElapsedMs) + ")";

                        if (res.SkippedWarnings.Count > 0)
                        {
                            MessageBox.Show(
                                "일부 암호 보호 또는 손상 PDF를 건너뛰고 병합을 완료했습니다.\r\n\r\n" + string.Join("\r\n", res.SkippedWarnings.ToArray()),
                                Program.AppName,
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }
                    }
                    else if (res.Stopped)
                    {
                        _summaryLabel.Text = "사용자 요청으로 중지되었습니다.";
                    }
                    else
                    {
                        _summaryLabel.Text = res.ErrorMessage;
                        MessageBox.Show(res.ErrorMessage, Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }

                    UpdateUiState();
                });
            });
        }

        private void StartPdfSplitJob()
        {
            if (_rbSplitCustomDir.Checked && string.IsNullOrEmpty(_txtSplitCustomDir.Text.Trim()))
            {
                MessageBox.Show("저장할 폴더를 선택하십시오.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            PdfSplitOptions opt = new PdfSplitOptions();
            if (_rbSplitPerPage.Checked) opt.Mode = PdfSplitMode.PerPage;
            else if (_rbSplitEveryN.Checked) opt.Mode = PdfSplitMode.EveryNPages;
            else opt.Mode = PdfSplitMode.ExtractRange;

            opt.PageRangeSpec = _txtSplitRange.Text.Trim();
            opt.PagesPerChunk = (int)_numSplitEveryN.Value;
            opt.Rotation = (PdfRotateOption)Math.Max(0, _cmbSplitRotate.SelectedIndex);
            opt.OverwriteExisting = _chkSplitOverwrite.Checked;
            opt.UseCustomOutputDir = _rbSplitCustomDir.Checked;
            opt.CustomOutputDir = _txtSplitCustomDir.Text.Trim();

            if (opt.Mode == PdfSplitMode.ExtractRange)
            {
                List<int> checkPages;
                string err;
                if (!FileFilterHelper.TryParsePageRanges(opt.PageRangeSpec, _splitTotalPages, out checkPages, out err)
                    || string.IsNullOrEmpty(opt.PageRangeSpec))
                {
                    MessageBox.Show(string.IsNullOrEmpty(err) ? "추출할 페이지 범위를 입력하십시오." : err, Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            string src = _splitSourcePath;
            _splitResultList.Items.Clear();

            BeginBackgroundTabJob("PDF를 분할하고 있습니다.", 1, delegate()
            {
                PdfOperationResult res = PdfiumEngine.SplitPdf(
                    src,
                    opt,
                    delegate() { return _cancelRequested; },
                    delegate(int done, int total, string cur)
                    {
                        SafeUi(delegate()
                        {
                            _progressBar.Maximum = Math.Max(1, total);
                            _progressBar.Value = Math.Min(done, total);
                            _progressCountLabel.Text = done.ToString() + " / " + total.ToString() + " 완료";
                        });
                    });

                SafeUi(delegate()
                {
                    if (_batchStopwatch != null) _batchStopwatch.Stop();
                    _isRunning = false;
                    _workerThread = null;

                    if (res.Success)
                    {
                        _splitLastOutput = res.OutputPath;
                        _splitResultList.BeginUpdate();
                        for (int i = 0; i < res.OutputPaths.Count; i++)
                        {
                            string p = res.OutputPaths[i];
                            long len = File.Exists(p) ? new FileInfo(p).Length : 0;
                            ListViewItem lvi = new ListViewItem(Path.GetFileName(p));
                            lvi.SubItems.Add(FileFilterHelper.FormatBytes(len));
                            lvi.SubItems.Add("완료");
                            lvi.SubItems.Add(p);
                            _splitResultList.Items.Add(lvi);
                        }
                        _splitResultList.EndUpdate();

                        _summaryLabel.Text = "분할 완료: " + res.OutputPaths.Count.ToString() + "개 파일 ("
                            + res.PageCount.ToString() + "페이지 · " + FileFilterHelper.FormatDuration(res.ElapsedMs) + ")";
                    }
                    else if (res.Stopped)
                    {
                        _summaryLabel.Text = "사용자 요청으로 중지되었습니다.";
                    }
                    else
                    {
                        _summaryLabel.Text = res.ErrorMessage;
                        MessageBox.Show(res.ErrorMessage, Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }

                    UpdateUiState();
                });
            });
        }

        private void StartPdfCompressJob()
        {
            if (_rbCompCustomDir.Checked && string.IsNullOrEmpty(_txtCompCustomDir.Text.Trim()))
            {
                MessageBox.Show("저장할 폴더를 선택하십시오.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            PdfCompressLevel level = _rbCompStrong.Checked ? PdfCompressLevel.Strong110Dpi : PdfCompressLevel.Standard150Dpi;
            bool overwrite = _chkCompOverwrite.Checked;
            string customDir = _rbCompCustomDir.Checked ? _txtCompCustomDir.Text.Trim() : string.Empty;

            for (int i = 0; i < _compItems.Count; i++)
            {
                _compItems[i].Status = "대기";
                _compItems[i].OutputSize = 0;
                _compItems[i].ElapsedMs = 0;
                _compItems[i].Note = string.Empty;
                SyncCompressRow(i);
            }

            int total = _compItems.Count;
            BeginBackgroundTabJob("PDF를 압축하고 있습니다.", total, delegate()
            {
                int completed = 0;
                long origSum = 0;
                long outSum = 0;

                for (int i = 0; i < total; i++)
                {
                    if (_cancelRequested)
                    {
                        int ci = i;
                        SafeUi(delegate()
                        {
                            _compItems[ci].Status = "중지됨";
                            SyncCompressRow(ci);
                        });
                        continue;
                    }

                    int idx = i;
                    string src = _compItems[idx].SourcePath;
                    SafeUi(delegate()
                    {
                        _compItems[idx].Status = "압축 중";
                        SyncCompressRow(idx);
                    });

                    PdfOperationResult r = PdfiumEngine.CompressPdf(
                        src,
                        customDir,
                        level,
                        overwrite,
                        delegate() { return _cancelRequested; },
                        null);

                    SafeUi(delegate()
                    {
                        _compItems[idx].ElapsedMs = r.ElapsedMs;
                        if (r.Stopped)
                        {
                            _compItems[idx].Status = "중지됨";
                        }
                        else if (r.Success)
                        {
                            completed++;
                            _compItems[idx].Status = "완료";
                            _compItems[idx].OutputPath = r.OutputPath;
                            _compItems[idx].OutputSize = r.OutputBytes;
                            _compItems[idx].Note = r.KeptOriginal ? "이미 최적 상태 (원본 유지)" : (level == PdfCompressLevel.Strong110Dpi ? "강력 압축 110 DPI" : "표준 압축 150 DPI");
                            origSum += r.OriginalBytes;
                            outSum += r.OutputBytes;
                            _compLastOutput = r.OutputPath;
                        }
                        else
                        {
                            _compItems[idx].Status = "실패";
                            _compItems[idx].Note = r.ErrorMessage;
                        }
                        SyncCompressRow(idx);
                        _progressBar.Value = Math.Min(idx + 1, total);
                        _progressCountLabel.Text = completed.ToString() + " / " + total.ToString() + " 완료";
                    });
                }

                SafeUi(delegate()
                {
                    if (_batchStopwatch != null) _batchStopwatch.Stop();
                    _isRunning = false;
                    _workerThread = null;
                    string elapsed = (_batchStopwatch != null) ? FileFilterHelper.FormatDuration(_batchStopwatch.ElapsedMilliseconds) : "-";
                    _summaryLabel.Text = completed > 0
                        ? "원본 합계 " + FileFilterHelper.FormatBytes(origSum) + " → 압축 합계 " + FileFilterHelper.FormatBytes(outSum)
                          + " · 절감률 " + FileFilterHelper.FormatReduction(origSum, outSum) + " · 총 소요 " + elapsed
                        : "압축 완료된 파일이 없습니다.";
                    UpdateUiState();
                });
            });
        }

        private void StartPdfToImageJob()
        {
            if (_rbP2iCustomDir.Checked && string.IsNullOrEmpty(_txtP2iCustomDir.Text.Trim()))
            {
                MessageBox.Show("저장할 폴더를 선택하십시오.", Program.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            PdfToImageOptions opt = new PdfToImageOptions();
            if (_cmbP2iDpi.SelectedIndex == 2) opt.Dpi = 300;
            else if (_cmbP2iDpi.SelectedIndex == 1) opt.Dpi = 200;
            else opt.Dpi = 150;
            opt.Format = (_cmbP2iFormat.SelectedIndex == 1) ? PdfImageFormatOption.Png : PdfImageFormatOption.Jpg;
            opt.PageRangeSpec = _txtP2iRange.Text.Trim();
            opt.CreateSubfolderForMultiPage = _chkP2iSubfolder.Checked;
            opt.OverwriteExisting = _chkP2iOverwrite.Checked;
            opt.UseCustomOutputDir = _rbP2iCustomDir.Checked;
            opt.CustomOutputDir = _txtP2iCustomDir.Text.Trim();

            for (int i = 0; i < _p2iItems.Count; i++)
            {
                _p2iItems[i].Status = "대기";
                _p2iItems[i].CreatedCount = 0;
                _p2iItems[i].ElapsedMs = 0;
                _p2iItems[i].Note = string.Empty;
                SyncPdfToImgRow(i);
            }

            int total = _p2iItems.Count;
            BeginBackgroundTabJob("PDF를 이미지로 변환하고 있습니다.", total, delegate()
            {
                int completed = 0;
                int totalImages = 0;

                for (int i = 0; i < total; i++)
                {
                    if (_cancelRequested)
                    {
                        int ci = i;
                        SafeUi(delegate() { _p2iItems[ci].Status = "중지됨"; SyncPdfToImgRow(ci); });
                        continue;
                    }

                    int idx = i;
                    string src = _p2iItems[idx].SourcePath;
                    SafeUi(delegate() { _p2iItems[idx].Status = "변환 중"; SyncPdfToImgRow(idx); });

                    PdfOperationResult r = PdfiumEngine.RenderPdfToImages(
                        src,
                        opt,
                        delegate() { return _cancelRequested; },
                        null);

                    SafeUi(delegate()
                    {
                        _p2iItems[idx].ElapsedMs = r.ElapsedMs;
                        if (r.Stopped)
                        {
                            _p2iItems[idx].Status = "중지됨";
                        }
                        else if (r.Success)
                        {
                            completed++;
                            totalImages += r.OutputPaths.Count;
                            _p2iItems[idx].Status = "완료";
                            _p2iItems[idx].CreatedCount = r.OutputPaths.Count;
                            _p2iItems[idx].OutputPath = r.OutputPath;
                            _p2iItems[idx].Note = opt.Dpi.ToString() + " DPI · " + (opt.Format == PdfImageFormatOption.Png ? "PNG" : "JPG");
                            _p2iLastOutput = r.OutputPath;
                        }
                        else
                        {
                            _p2iItems[idx].Status = "실패";
                            _p2iItems[idx].Note = r.ErrorMessage;
                        }
                        SyncPdfToImgRow(idx);
                        _progressBar.Value = Math.Min(idx + 1, total);
                        _progressCountLabel.Text = completed.ToString() + " / " + total.ToString() + " 완료";
                    });
                }

                SafeUi(delegate()
                {
                    if (_batchStopwatch != null) _batchStopwatch.Stop();
                    _isRunning = false;
                    _workerThread = null;
                    string elapsed = (_batchStopwatch != null) ? FileFilterHelper.FormatDuration(_batchStopwatch.ElapsedMilliseconds) : "-";
                    _summaryLabel.Text = completed > 0
                        ? "이미지 총 " + totalImages.ToString() + "장 생성 완료 · 총 소요 " + elapsed
                        : "변환 완료된 파일이 없습니다.";
                    UpdateUiState();
                });
            });
        }
    }
}
