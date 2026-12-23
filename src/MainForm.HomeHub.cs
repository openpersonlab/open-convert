using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;

namespace OpenConvert
{
    public sealed partial class MainForm
    {
        private Panel _homePanel;
        private Label _homePillLabel;
        private Label _homeTitleLabel;
        private Label _homeFooterHint;
        private readonly ToolCardControl[] _homeCards = new ToolCardControl[TabCount];

        // 3x2 홈 허브 카드 표시 순서 (1행: 변환 3종 / 2행: PDF 편집 3종)
        private static readonly int[] HomeCardTabOrder = new int[]
        {
            TabDocToPdf,
            TabImageToPdf,
            TabPdfToImage,
            TabPdfMerge,
            TabPdfSplit,
            TabPdfCompress
        };

        private void BuildHomeHubView()
        {
            _homePanel = new Panel();
            _homePanel.Dock = DockStyle.Fill;
            _homePanel.BackColor = ColorSurface;
            _homePanel.AllowDrop = true;
            _homePanel.DragEnter += HandleDragEnter;
            _homePanel.DragDrop += HandleHomeBackgroundDrop;

            _homePillLabel = new Label();
            _homePillLabel.AutoSize = true;
            _homePillLabel.Text = "OPENCONVERT · 100% 오프라인";
            _homePillLabel.Font = new Font("Malgun Gothic", 8.5f, FontStyle.Bold);
            _homePillLabel.ForeColor = ColorPrimary;
            _homePillLabel.BackColor = ColorAccentSoft;
            _homePillLabel.Padding = new Padding(12, 4, 12, 4);

            _homeTitleLabel = new Label();
            _homeTitleLabel.AutoSize = true;
            _homeTitleLabel.Text = "작업 선택";
            _homeTitleLabel.Font = new Font("Malgun Gothic", 18.5f, FontStyle.Bold);
            _homeTitleLabel.ForeColor = ColorTextPrimary;
            _homeTitleLabel.BackColor = Color.Transparent;

            _homeFooterHint = new Label();
            _homeFooterHint.AutoSize = true;
            _homeFooterHint.Text = "원하는 작업 카드를 클릭하거나, 변환할 파일을 카드 위로 바로 끌어다 놓으십시오.";
            _homeFooterHint.Font = new Font("Malgun Gothic", 9f, FontStyle.Regular);
            _homeFooterHint.ForeColor = ColorTextSecondary;
            _homeFooterHint.BackColor = Color.Transparent;

            _homePanel.Controls.Add(_homePillLabel);
            _homePanel.Controls.Add(_homeTitleLabel);
            _homePanel.Controls.Add(_homeFooterHint);

            for (int slot = 0; slot < HomeCardTabOrder.Length; slot++)
            {
                int targetTab = HomeCardTabOrder[slot];
                ToolCardControl card = CreateHomeCard(targetTab);
                card.Click += delegate(object sender, EventArgs e)
                {
                    if (!_isRunning)
                    {
                        SelectTab(targetTab);
                    }
                };
                card.FilesDropped += delegate(string[] files)
                {
                    if (!_isRunning && files != null && files.Length > 0)
                    {
                        SelectTab(targetTab);
                        RouteDroppedPathsToActiveTab(files);
                    }
                };
                _homeCards[slot] = card;
                _homePanel.Controls.Add(card);
            }

            _homePanel.Resize += delegate(object sender, EventArgs e)
            {
                LayoutHomeHub();
            };

            Controls.Add(_homePanel);
            _homePanel.BringToFront();
            LayoutHomeHub();
        }

        private ToolCardControl CreateHomeCard(int tabIndex)
        {
            switch (tabIndex)
            {
                case TabDocToPdf:
                    return new ToolCardControl(
                        tabIndex,
                        "문서 → PDF",
                        "문서 변환",
                        "Word·Excel·PPT·보고서(.out)를 저용량 PDF로 고속 변환합니다.",
                        Color.FromArgb(0, 119, 182),
                        Color.FromArgb(234, 241, 248));
                case TabImageToPdf:
                    return new ToolCardControl(
                        tabIndex,
                        "이미지 → PDF",
                        "이미지 변환",
                        "JPG·PNG·BMP·TIF 이미지를 묶거나 개별 PDF로 생성합니다.",
                        Color.FromArgb(217, 119, 6),
                        Color.FromArgb(254, 243, 199));
                case TabPdfToImage:
                    return new ToolCardControl(
                        tabIndex,
                        "PDF → JPG",
                        "이미지 추출",
                        "PDF 페이지를 150~300 DPI 고해상도 JPG·PNG로 저장합니다.",
                        Color.FromArgb(180, 125, 10),
                        Color.FromArgb(254, 249, 195));
                case TabPdfMerge:
                    return new ToolCardControl(
                        tabIndex,
                        "PDF 합치기",
                        "PDF 편집",
                        "여러 PDF를 벡터·한글 폰트 손상 없이 하나로 병합합니다.",
                        Color.FromArgb(234, 88, 12),
                        Color.FromArgb(255, 237, 213));
                case TabPdfSplit:
                    return new ToolCardControl(
                        tabIndex,
                        "PDF 분할",
                        "PDF 편집",
                        "원하는 페이지 추출, 페이지별 개별 분할 및 회전을 처리합니다.",
                        Color.FromArgb(220, 38, 38),
                        Color.FromArgb(254, 226, 226));
                default:
                    return new ToolCardControl(
                        tabIndex,
                        "PDF 압축",
                        "용량 절감",
                        "스캔·이미지 포함 PDF 용량을 표준·강력 모드로 줄입니다.",
                        Color.FromArgb(22, 163, 74),
                        Color.FromArgb(220, 252, 231));
            }
        }

        private void LayoutHomeHub()
        {
            if (_homePanel == null)
            {
                return;
            }

            int w = _homePanel.ClientSize.Width;
            int h = _homePanel.ClientSize.Height;

            int gapX = 20;
            int gapY = 18;
            int cardW = Math.Min(296, Math.Max(240, (w - 96 - gapX * 2) / 3));
            int cardH = Math.Min(172, Math.Max(148, (h - 210 - gapY) / 2));

            int gridW = cardW * 3 + gapX * 2;
            int gridH = cardH * 2 + gapY;
            int headerBlockH = 82;
            int footerBlockH = 38;
            int totalH = headerBlockH + gridH + footerBlockH;

            int startY = Math.Max(22, (h - totalH) / 2 - 6);
            int startX = Math.Max(24, (w - gridW) / 2);

            _homePillLabel.Location = new Point(Math.Max(16, (w - _homePillLabel.Width) / 2), startY);
            _homeTitleLabel.Location = new Point(Math.Max(16, (w - _homeTitleLabel.Width) / 2), _homePillLabel.Bottom + 8);

            int gridTop = startY + headerBlockH;
            for (int i = 0; i < HomeCardTabOrder.Length; i++)
            {
                int row = i / 3;
                int col = i % 3;
                int cx = startX + col * (cardW + gapX);
                int cy = gridTop + row * (cardH + gapY);
                if (_homeCards[i] != null)
                {
                    _homeCards[i].SetBounds(cx, cy, cardW, cardH);
                }
            }

            _homeFooterHint.Location = new Point(
                Math.Max(16, (w - _homeFooterHint.Width) / 2),
                gridTop + gridH + 20);
        }

        private void HandleHomeBackgroundDrop(object sender, DragEventArgs e)
        {
            if (_isRunning || e.Data == null || !e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                return;
            }

            string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (dropped == null || dropped.Length == 0)
            {
                return;
            }

            RouteDroppedFilesFromHome(dropped);
        }

        private void RouteDroppedFilesFromHome(string[] dropped)
        {
            int targetTab = GuessTargetTabForPaths(dropped);
            SelectTab(targetTab);
            RouteDroppedPathsToActiveTab(dropped);
        }

        private static int GuessTargetTabForPaths(string[] paths)
        {
            List<string> imgs = FileFilterHelper.CollectFilesByExtensions(paths, FileFilterHelper.ImageExtensions, true);
            List<string> pdfs = FileFilterHelper.CollectFilesByExtensions(paths, FileFilterHelper.PdfExtensions, true);
            List<string> docs = FileFilterHelper.CollectInputFiles(paths, true);

            if (docs.Count > 0)
            {
                return TabDocToPdf;
            }
            if (imgs.Count > 0)
            {
                return TabImageToPdf;
            }
            if (pdfs.Count >= 2)
            {
                return TabPdfMerge;
            }
            if (pdfs.Count == 1)
            {
                return TabPdfSplit;
            }
            return TabDocToPdf;
        }

        private sealed class ToolCardControl : Control
        {
            private readonly int _tabIndex;
            private readonly string _title;
            private readonly string _badgeText;
            private readonly string _description;
            private readonly Color _accentColor;
            private readonly Color _badgeBackColor;
            private bool _hovered;
            private bool _dragOver;

            public event Action<string[]> FilesDropped;

            public ToolCardControl(int tabIndex, string title, string badgeText, string description, Color accentColor, Color badgeBackColor)
            {
                _tabIndex = tabIndex;
                _title = title;
                _badgeText = badgeText;
                _description = description;
                _accentColor = accentColor;
                _badgeBackColor = badgeBackColor;

                SetStyle(ControlStyles.AllPaintingInWmPaint
                    | ControlStyles.OptimizedDoubleBuffer
                    | ControlStyles.UserPaint
                    | ControlStyles.ResizeRedraw, true);

                BackColor = ColorSurface;
                Cursor = Cursors.Hand;
                AllowDrop = true;
            }

            protected override void OnMouseEnter(EventArgs e)
            {
                base.OnMouseEnter(e);
                _hovered = true;
                Invalidate();
            }

            protected override void OnMouseLeave(EventArgs e)
            {
                base.OnMouseLeave(e);
                _hovered = false;
                Invalidate();
            }

            protected override void OnDragEnter(DragEventArgs drgevent)
            {
                base.OnDragEnter(drgevent);
                if (drgevent.Data != null && drgevent.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    drgevent.Effect = DragDropEffects.Copy;
                    _dragOver = true;
                    Invalidate();
                }
                else
                {
                    drgevent.Effect = DragDropEffects.None;
                }
            }

            protected override void OnDragLeave(EventArgs e)
            {
                base.OnDragLeave(e);
                _dragOver = false;
                Invalidate();
            }

            protected override void OnDragDrop(DragEventArgs drgevent)
            {
                base.OnDragDrop(drgevent);
                _dragOver = false;
                Invalidate();
                if (drgevent.Data != null && drgevent.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = drgevent.Data.GetData(DataFormats.FileDrop) as string[];
                    if (files != null && files.Length > 0 && FilesDropped != null)
                    {
                        FilesDropped(files);
                    }
                }
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

                RectangleF cardRect = new RectangleF(3f, 2f, Width - 7f, Height - 7f);
                bool activeVisual = _hovered || _dragOver;

                // 부드러운 2겹 카드 그림자
                RectangleF sh2 = new RectangleF(cardRect.X, cardRect.Y + 3f, cardRect.Width, cardRect.Height);
                RectangleF sh1 = new RectangleF(cardRect.X, cardRect.Y + 1.5f, cardRect.Width, cardRect.Height);
                using (GraphicsPath p2 = MakeRoundedRect(sh2, 12f))
                using (SolidBrush b2 = new SolidBrush(Color.FromArgb(activeVisual ? 22 : 12, 11, 30, 56)))
                {
                    g.FillPath(b2, p2);
                }
                using (GraphicsPath p1 = MakeRoundedRect(sh1, 12f))
                using (SolidBrush b1 = new SolidBrush(Color.FromArgb(activeVisual ? 26 : 14, 11, 30, 56)))
                {
                    g.FillPath(b1, p1);
                }

                // 카드 본체
                using (GraphicsPath cardPath = MakeRoundedRect(cardRect, 12f))
                {
                    Color fill = _dragOver
                        ? Color.FromArgb(240, 248, 255)
                        : (_hovered ? Color.FromArgb(252, 254, 255) : ColorBg);
                    using (SolidBrush fillBrush = new SolidBrush(fill))
                    {
                        g.FillPath(fillBrush, cardPath);
                    }

                    Color borderCol = activeVisual ? ColorPrimary : ColorBorder;
                    float borderW = activeVisual ? 1.8f : 1.0f;
                    using (Pen borderPen = new Pen(borderCol, borderW))
                    {
                        g.DrawPath(borderPen, cardPath);
                    }
                }

                // 좌상단 벡터 아이콘 (46x46)
                RectangleF iconBox = new RectangleF(cardRect.X + 18f, cardRect.Y + 16f, 46f, 46f);
                DrawToolVectorIcon(g, _tabIndex, iconBox);

                // 우상단 카테고리 배지 필
                using (Font badgeFont = new Font("Malgun Gothic", 8.2f, FontStyle.Bold))
                {
                    SizeF badgeSz = g.MeasureString(_badgeText, badgeFont);
                    float pillW = badgeSz.Width + 14f;
                    float pillH = 22f;
                    RectangleF pillRect = new RectangleF(cardRect.Right - pillW - 16f, cardRect.Y + 18f, pillW, pillH);
                    using (GraphicsPath pillPath = MakeRoundedRect(pillRect, pillH * 0.5f))
                    using (SolidBrush pillBg = new SolidBrush(_badgeBackColor))
                    using (SolidBrush pillFg = new SolidBrush(_accentColor))
                    {
                        g.FillPath(pillBg, pillPath);
                        StringFormat sfCenter = new StringFormat();
                        sfCenter.Alignment = StringAlignment.Center;
                        sfCenter.LineAlignment = StringAlignment.Center;
                        g.DrawString(_badgeText, badgeFont, pillFg, pillRect, sfCenter);
                    }
                }

                // 제목
                float textX = cardRect.X + 18f;
                float textW = cardRect.Width - 36f;
                float titleY = iconBox.Bottom + 12f;
                using (Font titleFont = new Font("Malgun Gothic", 12f, FontStyle.Bold))
                using (SolidBrush titleBrush = new SolidBrush(ColorTextPrimary))
                {
                    g.DrawString(_title, titleFont, titleBrush, new RectangleF(textX, titleY, textW, 24f));
                }

                // 2줄 설명
                float descY = titleY + 26f;
                using (Font descFont = new Font("Malgun Gothic", 8.8f, FontStyle.Regular))
                using (SolidBrush descBrush = new SolidBrush(ColorTextSecondary))
                {
                    RectangleF descRect = new RectangleF(textX, descY, textW, Math.Max(34f, cardRect.Bottom - descY - 12f));
                    g.DrawString(_description, descFont, descBrush, descRect);
                }
            }

            private static void DrawToolVectorIcon(Graphics g, int tabIndex, RectangleF box)
            {
                float x = box.X;
                float y = box.Y;
                float s = box.Width;

                switch (tabIndex)
                {
                    case TabDocToPdf:
                        // 좌상단 연파랑 DOC 타일 + 우하단 딥블루 화살표 타일
                        FillTile(g, new RectangleF(x, y, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(207, 227, 250));
                        DrawBadgeLetter(g, new RectangleF(x, y, s * 0.56f, s * 0.56f), "W", Color.FromArgb(29, 78, 216), 12f);
                        FillTile(g, new RectangleF(x + s * 0.40f, y + s * 0.40f, s * 0.58f, s * 0.58f), 6f, Color.FromArgb(0, 119, 182));
                        DrawDiagonalArrow(g, x + s * 0.56f, y + s * 0.56f, x + s * 0.82f, y + s * 0.82f, Color.White, 2.2f);
                        break;

                    case TabImageToPdf:
                        // 좌상단 골드 JPG 타일 + 우하단 연골드 화살표 타일
                        FillTile(g, new RectangleF(x, y, s * 0.58f, s * 0.58f), 6f, Color.FromArgb(217, 155, 16));
                        DrawBadgeLetter(g, new RectangleF(x, y, s * 0.58f, s * 0.58f), "JPG", Color.White, 7.5f);
                        FillTile(g, new RectangleF(x + s * 0.42f, y + s * 0.42f, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(250, 232, 162));
                        DrawDiagonalArrow(g, x + s * 0.57f, y + s * 0.57f, x + s * 0.82f, y + s * 0.82f, Color.FromArgb(161, 98, 7), 2.2f);
                        break;

                    case TabPdfToImage:
                        // 좌상단 연골드 화살표 타일 + 우하단 골드 산/태양 이미지 타일
                        FillTile(g, new RectangleF(x, y, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(250, 232, 162));
                        DrawDiagonalArrow(g, x + s * 0.14f, y + s * 0.14f, x + s * 0.40f, y + s * 0.40f, Color.FromArgb(161, 98, 7), 2.2f);
                        RectangleF picRect = new RectangleF(x + s * 0.40f, y + s * 0.40f, s * 0.58f, s * 0.58f);
                        FillTile(g, picRect, 6f, Color.FromArgb(217, 155, 16));
                        // 산과 해 벡터 일러스트
                        using (SolidBrush wb = new SolidBrush(Color.White))
                        {
                            g.FillEllipse(wb, picRect.X + picRect.Width * 0.22f, picRect.Y + picRect.Height * 0.22f, 5f, 5f);
                            PointF[] mt = new PointF[]
                            {
                                new PointF(picRect.X + 4f, picRect.Bottom - 5f),
                                new PointF(picRect.X + picRect.Width * 0.48f, picRect.Y + picRect.Height * 0.44f),
                                new PointF(picRect.X + picRect.Width * 0.72f, picRect.Y + picRect.Height * 0.64f),
                                new PointF(picRect.Right - 4f, picRect.Bottom - 5f)
                            };
                            g.FillPolygon(wb, mt);
                        }
                        break;

                    case TabPdfMerge:
                        // 좌상단·우하단 코랄 오렌지 타일 2개가 중앙으로 모이는 화살표
                        FillTile(g, new RectangleF(x, y, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(234, 88, 12));
                        DrawDiagonalArrow(g, x + s * 0.13f, y + s * 0.13f, x + s * 0.41f, y + s * 0.41f, Color.White, 2.2f);
                        FillTile(g, new RectangleF(x + s * 0.42f, y + s * 0.42f, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(249, 115, 22));
                        DrawDiagonalArrow(g, x + s * 0.85f, y + s * 0.85f, x + s * 0.57f, y + s * 0.57f, Color.White, 2.2f);
                        break;

                    case TabPdfSplit:
                        // 좌상단·우하단 레드코랄 타일 2개가 바깥으로 갈라지는 화살표
                        FillTile(g, new RectangleF(x, y, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(220, 38, 38));
                        DrawDiagonalArrow(g, x + s * 0.41f, y + s * 0.41f, x + s * 0.13f, y + s * 0.13f, Color.White, 2.2f);
                        FillTile(g, new RectangleF(x + s * 0.42f, y + s * 0.42f, s * 0.56f, s * 0.56f), 6f, Color.FromArgb(239, 68, 68));
                        DrawDiagonalArrow(g, x + s * 0.57f, y + s * 0.57f, x + s * 0.85f, y + s * 0.85f, Color.White, 2.2f);
                        break;

                    default:
                        // 2x2 에메랄드 그린 미니 타일 4개가 중앙으로 압축되는 화살표
                        float gGap = 4f;
                        float ms = (s - gGap) * 0.5f;
                        Color green = Color.FromArgb(34, 160, 72);
                        RectangleF tl = new RectangleF(x, y, ms, ms);
                        RectangleF tr = new RectangleF(x + ms + gGap, y, ms, ms);
                        RectangleF bl = new RectangleF(x, y + ms + gGap, ms, ms);
                        RectangleF br = new RectangleF(x + ms + gGap, y + ms + gGap, ms, ms);
                        FillTile(g, tl, 4f, green);
                        FillTile(g, tr, 4f, green);
                        FillTile(g, bl, 4f, green);
                        FillTile(g, br, 4f, green);
                        DrawDiagonalArrow(g, tl.X + 4.5f, tl.Y + 4.5f, tl.Right - 4.5f, tl.Bottom - 4.5f, Color.White, 1.8f);
                        DrawDiagonalArrow(g, tr.Right - 4.5f, tr.Y + 4.5f, tr.X + 4.5f, tr.Bottom - 4.5f, Color.White, 1.8f);
                        DrawDiagonalArrow(g, bl.X + 4.5f, bl.Bottom - 4.5f, bl.Right - 4.5f, bl.Y + 4.5f, Color.White, 1.8f);
                        DrawDiagonalArrow(g, br.Right - 4.5f, br.Bottom - 4.5f, br.X + 4.5f, br.Y + 4.5f, Color.White, 1.8f);
                        break;
                }
            }

            private static void FillTile(Graphics g, RectangleF rect, float radius, Color color)
            {
                using (GraphicsPath path = MakeRoundedRect(rect, radius))
                using (SolidBrush br = new SolidBrush(color))
                {
                    g.FillPath(br, path);
                }
            }

            private static void DrawBadgeLetter(Graphics g, RectangleF rect, string text, Color color, float fontPt)
            {
                using (Font f = new Font("Segoe UI", fontPt, FontStyle.Bold))
                using (SolidBrush br = new SolidBrush(color))
                {
                    StringFormat sf = new StringFormat();
                    sf.Alignment = StringAlignment.Center;
                    sf.LineAlignment = StringAlignment.Center;
                    g.DrawString(text, f, br, rect, sf);
                }
            }

            private static void DrawDiagonalArrow(Graphics g, float x1, float y1, float x2, float y2, Color color, float width)
            {
                using (Pen pen = new Pen(color, width))
                {
                    pen.StartCap = LineCap.Round;
                    pen.EndCap = LineCap.Round;
                    g.DrawLine(pen, x1, y1, x2, y2);

                    double angle = Math.Atan2(y2 - y1, x2 - x1);
                    float headLen = width * 2.5f;
                    float a1 = (float)(angle + Math.PI * 0.78);
                    float a2 = (float)(angle - Math.PI * 0.78);
                    g.DrawLine(pen, x2, y2, x2 + (float)(Math.Cos(a1) * headLen), y2 + (float)(Math.Sin(a1) * headLen));
                    g.DrawLine(pen, x2, y2, x2 + (float)(Math.Cos(a2) * headLen), y2 + (float)(Math.Sin(a2) * headLen));
                }
            }

            private static GraphicsPath MakeRoundedRect(RectangleF rect, float radius)
            {
                GraphicsPath path = new GraphicsPath();
                float d = radius * 2f;
                if (d > rect.Width) d = rect.Width;
                if (d > rect.Height) d = rect.Height;
                path.AddArc(rect.X, rect.Y, d, d, 180f, 90f);
                path.AddArc(rect.Right - d, rect.Y, d, d, 270f, 90f);
                path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0f, 90f);
                path.AddArc(rect.X, rect.Bottom - d, d, d, 90f, 90f);
                path.CloseFigure();
                return path;
            }
        }
    }
}
