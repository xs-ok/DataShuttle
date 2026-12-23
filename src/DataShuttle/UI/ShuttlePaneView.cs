using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    /// <summary>
    /// COM-visible WinForms control hosted by Word as a custom task pane. All state
    /// is stored in the active document; this control only presents and edits it.
    /// </summary>
    [ComVisible(true)]
    [Guid("A7B3C2D1-4E5F-4A6B-8C7D-9E0F1A2B3C4D")]
    [ProgId("DataShuttle.PaneHost")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class ShuttlePaneView : UserControl
    {
        private AddIn _addin;
        private DocumentState _state = new DocumentState();
        private Dictionary<string, int> _counts = new Dictionary<string, int>();
        private Dictionary<string, Color> _referenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _lastOrdinals = new Dictionary<string, int>();

        private CardPanel _sourceCard;
        private Label _sourceTitle, _lastUpdatedLabel, _workbookLabel, _sheetLabel, _summaryLabel, _historyIntro;
        private TextButton _chooseLink;
        private RoundedButton _highlightLink, _blackLink;
        private SelectorButton _sheetSelector;
        private RoundedButton _updateButton;
        private TabButton _tabData, _tabHistory;
        private Panel _contentPanel, _dataPage, _historyPage;
        private SearchBox _searchBox;
        private DataListBox _dataList;
        private HistoryListBox _historyList;
        private EmptyStatePanel _dataEmpty, _historyEmpty;
        private StatusBanner _statusBanner;
        private ToolTip _toolTip;
        private ColorPaletteForm _activePalette;
        private bool _suppressSheetNotify;
        private bool _snapshotApplied;
        private string _activeTab = "data";
        private string _lastErrorMessage = "";
        private bool _disposed;

        public ShuttlePaneView()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            DoubleBuffered = true;
            BackColor = Theme.Background;
            Font = Theme.Font(9f);
            AutoScaleMode = AutoScaleMode.None;

            BuildControls();
            _addin = AddIn.Current;
            if (_addin != null) _addin.AttachPaneView(this);

            Resize += delegate { LayoutPane(); };
            _dataPage.Resize += delegate { LayoutDataPage(); };
            _historyPage.Resize += delegate { LayoutHistoryPage(); };
            Load += delegate
            {
                LayoutPane();
                if (!_snapshotApplied) RefreshFromDocument();
            };
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            int actualDpi = Theme.GetDpi(Handle);
            float dpiScale = actualDpi / 96f;
            Diagnostics.Info("Pane handle created: actualDpi=" + actualDpi + ", Width=" + Width +
                             ", Height=" + Height + ", ClientSize=" + ClientSize + ", Theme.Scale=" + Theme.Scale);
            if (dpiScale < 0.75f) dpiScale = 1f;
            if (Math.Abs(Theme.Scale - dpiScale) > 0.01f)
            {
                Theme.Scale = dpiScale;
                Diagnostics.Info("Pane applying layout scale=" + Theme.Scale);
                if (_dataList != null) _dataList.ApplyScale();
                if (_historyList != null) _historyList.ApplyScale();
                LayoutPane();
                Invalidate(true);
            }
        }

        private void BuildControls()
        {
            _toolTip = new ToolTip { AutoPopDelay = 12000, InitialDelay = 450, ReshowDelay = 100, ShowAlways = true };

            _sourceCard = new CardPanel { CornerRadius = 14, CardColor = Theme.Surface, CardBorderColor = Theme.Border };
            _sourceCard.Paint += SourceCardOnPaint;
            Controls.Add(_sourceCard);

            _sourceTitle = MakeLabel("数据源", Theme.Font(8.2f, FontStyle.Bold), Theme.TextSecondary);
            _sourceCard.Controls.Add(_sourceTitle);
            _lastUpdatedLabel = MakeLabel("", Theme.Font(7.8f), Theme.TextMuted);
            _lastUpdatedLabel.TextAlign = ContentAlignment.MiddleRight;
            _sourceCard.Controls.Add(_lastUpdatedLabel);

            _workbookLabel = MakeLabel("尚未选择Excel工作簿", Theme.Font(9.2f, FontStyle.Bold), Theme.TextSecondary);
            _workbookLabel.AutoEllipsis = true;
            _workbookLabel.Cursor = Cursors.Hand;
            _workbookLabel.Click += delegate { ChooseWorkbook(); };
            _sourceCard.Controls.Add(_workbookLabel);

            _chooseLink = new TextButton
            {
                Text = "选择",
                Font = Theme.Font(8.6f, FontStyle.Bold),
                BackColor = Theme.Surface,
                TextColor = Theme.Primary,
                HoverTextColor = Theme.PrimaryDark,
                HoverBackColor = Theme.PrimarySoft,
                CornerRadius = 6
            };
            _chooseLink.Click += delegate { ChooseWorkbook(); };
            _sourceCard.Controls.Add(_chooseLink);

            _sheetLabel = MakeLabel("工作表", Theme.Font(8.4f), Theme.TextSecondary);
            _sheetLabel.TextAlign = ContentAlignment.MiddleLeft;
            _sourceCard.Controls.Add(_sheetLabel);

            _sheetSelector = new SelectorButton { BackColor = Theme.Surface };
            _sheetSelector.SheetChosen += OnSheetChosen;
            _sourceCard.Controls.Add(_sheetSelector);

            _updateButton = new RoundedButton
            {
                Text = "更新数据",
                BackColor = Theme.Surface,
                NormalFill = Theme.Primary,
                HoverFill = Theme.PrimaryDark,
                PressFill = Color.FromArgb(23, 64, 178),
                CornerRadius = 9,
                Font = Theme.Font(9.8f, FontStyle.Bold)
            };
            _updateButton.Click += delegate { UpdateData(); };
            _sourceCard.Controls.Add(_updateButton);

            _tabData = new TabButton { Text = "数据", BackColor = Theme.Background };
            _tabData.Click += delegate { ShowTab("data"); };
            Controls.Add(_tabData);
            _tabHistory = new TabButton { Text = "更新记录", BackColor = Theme.Background };
            _tabHistory.Click += delegate { ShowTab("history"); };
            Controls.Add(_tabHistory);

            _contentPanel = new Panel { BackColor = Theme.Background };
            Controls.Add(_contentPanel);

            _dataPage = new Panel { BackColor = Theme.Background, Dock = DockStyle.Fill };
            _contentPanel.Controls.Add(_dataPage);

            _searchBox = new SearchBox { BackColor = Theme.Background };
            _searchBox.SearchTextChanged += delegate { ApplyFilter(); };
            _dataPage.Controls.Add(_searchBox);

            _summaryLabel = MakeLabel("共 0 项 · 0 处引用", Theme.Font(8.2f), Theme.TextSecondary);
            _summaryLabel.AutoEllipsis = true;
            _summaryLabel.BackColor = Theme.Background;
            _dataPage.Controls.Add(_summaryLabel);

            _highlightLink = new RoundedButton
            {
                Text = "突出显示", Font = Theme.Font(8.1f, FontStyle.Bold), BackColor = Theme.Background,
                NormalFill = Theme.PrimarySoft, HoverFill = Theme.PrimarySoftStrong,
                PressFill = Color.FromArgb(191, 219, 254), ButtonTextColor = Theme.PrimaryDark,
                OutlineColor = Color.FromArgb(191, 219, 254), ShowBorder = true, CornerRadius = 7
            };
            _highlightLink.Click += delegate { RunGuarded(delegate { if (_addin != null) _addin.HighlightFromPane(); }); };
            _dataPage.Controls.Add(_highlightLink);

            _blackLink = new RoundedButton
            {
                Text = "一键黑色", Font = Theme.Font(8.1f, FontStyle.Bold), BackColor = Theme.Background,
                NormalFill = Theme.PrimarySoft, HoverFill = Theme.PrimarySoftStrong,
                PressFill = Color.FromArgb(191, 219, 254), ButtonTextColor = Theme.PrimaryDark,
                OutlineColor = Color.FromArgb(191, 219, 254), ShowBorder = true, CornerRadius = 7
            };
            _blackLink.Click += delegate { RunGuarded(delegate { if (_addin != null) _addin.BlackFromPane(); }); };
            _dataPage.Controls.Add(_blackLink);

            _dataList = new DataListBox { BackColor = Theme.Background };
            _dataList.DataDoubleClicked += OnDataDoubleClicked;
            _dataList.ContextRequested += OnDataContextRequested;
            _dataList.ColorApplyRequested += OnDataColorApplyRequested;
            _dataList.ColorPickerRequested += OnDataColorPickerRequested;
            _dataPage.Controls.Add(_dataList);

            _dataEmpty = new EmptyStatePanel
            {
                Glyph = "table",
                Title = "还没有数据",
                Body = "选择Excel工作簿并点击“更新数据”，读取的数据名称和数值会显示在这里。",
                BackColor = Theme.Background
            };
            _dataPage.Controls.Add(_dataEmpty);

            _historyPage = new Panel { BackColor = Theme.Background, Dock = DockStyle.Fill, Visible = false };
            _contentPanel.Controls.Add(_historyPage);

            _historyIntro = MakeLabel("单击一条变化记录，可定位到对应的数据卡片。",
                Theme.Font(8.1f), Theme.TextMuted);
            _historyIntro.AutoEllipsis = true;
            _historyPage.Controls.Add(_historyIntro);

            _historyList = new HistoryListBox { BackColor = Theme.Background };
            _historyList.ChangeClicked += OnHistoryChangeClicked;
            _historyPage.Controls.Add(_historyList);

            _historyEmpty = new EmptyStatePanel
            {
                Glyph = "clock",
                Title = "还没有更新记录",
                Body = "完成一次导入或更新后，可以在这里核对每项数据发生了什么变化。",
                BackColor = Theme.Background
            };
            _historyPage.Controls.Add(_historyEmpty);

            _statusBanner = new StatusBanner { Visible = false };
            Controls.Add(_statusBanner);

            _tabData.Active = true;
            _dataPage.BringToFront();
        }

        private Label MakeLabel(string text, Font font, Color color)
        {
            return new Label
            {
                Text = text,
                Font = font,
                ForeColor = color,
                BackColor = Theme.Surface,
                AutoSize = false,
                TextAlign = ContentAlignment.MiddleLeft,
                UseMnemonic = false,
                Padding = Padding.Empty,
                Margin = Padding.Empty
            };
        }

        private void SourceCardOnPaint(object sender, PaintEventArgs e)
        {
            DrawExcelIcon(e.Graphics, Theme.Px(14), Theme.Px(36), Theme.Px(18), _state.HasSource);
        }

        private static void DrawExcelIcon(Graphics g, int x, int y, int size, bool active)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color fill = active ? Color.FromArgb(16, 124, 65) : Color.FromArgb(152, 162, 179);
            var rect = new Rectangle(x, y, size, size);
            Theme.FillRound(g, rect, Theme.Px(4), fill);
            using (var font = new Font("Segoe UI", size * 0.64f, FontStyle.Bold, GraphicsUnit.Pixel))
            {
                TextRenderer.DrawText(g, "X", font, rect, Color.White,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Bitmap logo = BrandAssets.Logo;
            if (logo != null)
            {
                // Fit the tall ribbon mark in the left side of the existing 64-DIP header.
                // The source asset already includes a small transparent safety margin.
                var slot = new RectangleF(Theme.Px(14), Theme.Px(8), Theme.Px(42), Theme.Px(48));
                float logoHeight = slot.Height;
                float logoWidth = logoHeight * logo.Width / logo.Height;
                var destination = new RectangleF(
                    slot.X + (slot.Width - logoWidth) / 2f,
                    slot.Y,
                    logoWidth,
                    logoHeight);
                var oldInterpolation = g.InterpolationMode;
                var oldOffset = g.PixelOffsetMode;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(logo, destination);
                g.InterpolationMode = oldInterpolation;
                g.PixelOffsetMode = oldOffset;
            }
            using (var titleFont = Theme.Font(16f, FontStyle.Bold))
            {
                TextRenderer.DrawText(g, "数据穿梭", titleFont,
                    new Rectangle(Theme.Px(64), Theme.Px(9), Theme.Px(250), Theme.Px(30)), Theme.TextPrimary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            using (var subtitleFont = Theme.Font(8.4f))
            {
                TextRenderer.DrawText(g, "数据穿梭，一键成章", subtitleFont,
                    new Rectangle(Theme.Px(65), Theme.Px(38), Theme.Px(270), Theme.Px(18)), Theme.TextSecondary,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
        }

        private void LayoutPane()
        {
            if (_disposed || IsDisposed) return;
            int width = ClientSize.Width;
            int height = ClientSize.Height;
            if (width < Theme.Px(50) || height < Theme.Px(100)) return;
            int margin = Theme.Px(14);
            int cardHeight = Theme.Px(158);
            int cardTop = Theme.Px(64);
            _sourceCard.SetBounds(margin, cardTop, Math.Max(Theme.Px(80), width - margin * 2), cardHeight);
            int cw = _sourceCard.ClientSize.Width;
            _sourceTitle.SetBounds(Theme.Px(14), Theme.Px(10), Theme.Px(120), Theme.Px(18));
            _lastUpdatedLabel.SetBounds(Math.Max(Theme.Px(80), cw - Theme.Px(190)), Theme.Px(10), Theme.Px(176), Theme.Px(18));
            _workbookLabel.SetBounds(Theme.Px(40), Theme.Px(32), Math.Max(Theme.Px(30), cw - Theme.Px(40 + 14 + 50)), Theme.Px(24));
            _chooseLink.SetBounds(Math.Max(Theme.Px(60), cw - Theme.Px(14 + 46)), Theme.Px(32), Theme.Px(46), Theme.Px(24));
            _sheetLabel.SetBounds(Theme.Px(14), Theme.Px(67), Theme.Px(42), Theme.Px(28));
            _sheetSelector.SetBounds(Theme.Px(60), Theme.Px(63), Math.Max(Theme.Px(50), cw - Theme.Px(74)), Theme.Px(36));
            _updateButton.SetBounds(Theme.Px(14), Theme.Px(107), Math.Max(Theme.Px(50), cw - Theme.Px(28)), Theme.Px(38));

            int y = cardTop + cardHeight + Theme.Px(6);
            _tabData.SetBounds(margin + Theme.Px(2), y, Theme.Px(80), Theme.Px(40));
            _tabHistory.SetBounds(margin + Theme.Px(82), y, Theme.Px(106), Theme.Px(40));
            y += Theme.Px(40);

            int contentTop = y + Theme.Px(4);
            bool showStatus = !string.IsNullOrEmpty(_statusBanner.MessageText);
            int bottomGap = Theme.Px(8);
            int statusHeight = Theme.Px(40);
            int footerHeight = bottomGap + (showStatus ? statusHeight + Theme.Px(6) : 0);
            if (showStatus)
                _statusBanner.SetBounds(margin, height - bottomGap - statusHeight,
                    Math.Max(Theme.Px(50), width - margin * 2), statusHeight);
            int contentHeight = Math.Max(Theme.Px(40), height - contentTop - footerHeight);
            _contentPanel.SetBounds(0, contentTop, width, contentHeight);
            LayoutDataPage();
            LayoutHistoryPage();
        }

        private void LayoutDataPage()
        {
            int width = _dataPage.ClientSize.Width;
            int height = _dataPage.ClientSize.Height;
            if (width < Theme.Px(50) || height < Theme.Px(20)) return;
            _searchBox.SetBounds(Theme.Px(14), Theme.Px(4), Math.Max(Theme.Px(60), width - Theme.Px(28)), Theme.Px(38));
            int right = width - Theme.Px(14);
            _blackLink.SetBounds(right - Theme.Px(64), Theme.Px(46), Theme.Px(64), Theme.Px(26));
            _highlightLink.SetBounds(right - Theme.Px(64) - Theme.Px(6) - Theme.Px(64), Theme.Px(46), Theme.Px(64), Theme.Px(26));
            _summaryLabel.SetBounds(Theme.Px(16), Theme.Px(46), Math.Max(Theme.Px(40), _highlightLink.Left - Theme.Px(8) - Theme.Px(16)), Theme.Px(26));
            int listTop = Theme.Px(80);
            int listHeight = Math.Max(Theme.Px(30), height - listTop);
            _dataList.SetBounds(0, listTop, width, listHeight);
            _dataEmpty.SetBounds(0, listTop, width, listHeight);
        }

        private void LayoutHistoryPage()
        {
            int width = _historyPage.ClientSize.Width;
            int height = _historyPage.ClientSize.Height;
            if (width < Theme.Px(50) || height < Theme.Px(20)) return;
            _historyIntro.SetBounds(Theme.Px(16), Theme.Px(6), Math.Max(Theme.Px(60), width - Theme.Px(32)), Theme.Px(22));
            int top = Theme.Px(32);
            _historyList.SetBounds(0, top, width, Math.Max(Theme.Px(30), height - top));
            _historyEmpty.SetBounds(0, top, width, Math.Max(Theme.Px(30), height - top));
        }

        internal void RefreshFromDocument()
        {
            if (_disposed || IsDisposed) return;
            if (_addin == null) _addin = AddIn.Current;
            var state = new DocumentState();
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            var referenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
            string error = null;
            try
            {
                var doc = _addin == null ? null : _addin.ActiveDocOrNull();
                if (doc != null && _addin.Engine != null)
                {
                    state = _addin.Engine.LoadState(doc);
                    counts = _addin.Engine.GetUsageCounts(doc, state, out referenceColors);
                }
            }
            catch (Exception ex)
            {
                error = ex.Message;
                Diagnostics.Error("RefreshFromDocument", ex);
            }

            ApplySnapshot(state, counts, referenceColors);
            if (!string.IsNullOrEmpty(error))
            {
                _lastErrorMessage = error;
                _updateButton.Enabled = false;
                SetStatus(error, true);
            }
        }

        /// <summary>
        /// Renders an already loaded state and usage-count snapshot. Used immediately after an
        /// update so the UI does not reopen the document variables or rescan content controls.
        /// </summary>
        internal void ApplySnapshot(DocumentState state, Dictionary<string, int> counts,
            Dictionary<string, Color> referenceColors = null)
        {
            if (_disposed || IsDisposed) return;
            if (_addin == null) _addin = AddIn.Current;
            if (state == null) state = new DocumentState();
            if (counts == null) counts = new Dictionary<string, int>(StringComparer.Ordinal);
            if (referenceColors == null) referenceColors = new Dictionary<string, Color>(StringComparer.Ordinal);
            _snapshotApplied = true;
            _state = state;
            _counts = counts;
            _referenceColors = referenceColors;
            _lastErrorMessage = "";

            _workbookLabel.Text = state.HasSource ? state.WorkbookName : "尚未选择Excel工作簿";
            _workbookLabel.ForeColor = state.HasSource ? Theme.TextPrimary : Theme.TextSecondary;
            _toolTip.SetToolTip(_workbookLabel, state.HasSource ? state.WorkbookPath : "点击选择Excel工作簿");
            _lastUpdatedLabel.Text = state.LastUpdatedAt.HasValue
                ? "上次更新 " + TimeText.ToLocal(state.LastUpdatedAt.Value).ToString("MM-dd HH:mm")
                : (state.HasSource ? "尚未导入" : "");
            _chooseLink.Enabled = _addin != null && _addin.ActiveDocOrNull() != null;
            _updateButton.Enabled = state.HasSource && !string.IsNullOrWhiteSpace(state.SheetName) && string.IsNullOrEmpty(_lastErrorMessage);

            List<string> sheetNames = new List<string>();
            if (state.HasSource) sheetNames = _addin.GetSheetNamesForDisplay(_addin.ActiveDocOrNull(), state.WorkbookPath);
            _suppressSheetNotify = true;
            _sheetSelector.SetItems(sheetNames, state.HasSource ? state.SheetName : "");
            _sheetSelector.Enabled = sheetNames.Count > 0;
            _sheetSelector.BackColor = Theme.Surface;
            _suppressSheetNotify = false;

            _tabData.BadgeText = state.Items.Count > 0 ? state.Items.Count.ToString() : "";
            _tabHistory.BadgeText = state.History.Count > 0 ? state.History.Count.ToString() : "";
            _dataList.SetItems(state.Items, counts, _referenceColors, _searchBox.SearchText);
            _historyList.SetRecords(state.History);
            UpdateDataVisibility();
            UpdateSummary();
            _historyEmpty.Visible = _historyList.Items.Count == 0;
            _historyList.Visible = !_historyEmpty.Visible;
            Invalidate();
        }

        private void UpdateSummary()
        {
            int totalRefs = 0;
            foreach (var pair in _counts) totalRefs += pair.Value;
            int total = _dataList.TotalCount;
            int shown = _dataList.Items.Count;
            string text;
            if (!string.IsNullOrWhiteSpace(_searchBox.SearchText))
                text = "找到 " + shown + " / " + total + " 项 · " + totalRefs + " 处引用";
            else
                text = "共 " + total + " 项 · " + totalRefs + " 处引用";
            _summaryLabel.Text = text;
        }

        private void UpdateDataVisibility()
        {
            int total = _dataList.TotalCount;
            int shown = _dataList.Items.Count;
            if (total == 0)
            {
                _dataList.Visible = false;
                _dataEmpty.Visible = true;
                _dataEmpty.Glyph = "table";
                _dataEmpty.Title = "还没有数据";
                _dataEmpty.Body = "选择Excel工作簿并点击“更新数据”，读取的数据名称和数值会显示在这里。";
                _dataEmpty.Invalidate();
            }
            else if (shown == 0)
            {
                _dataList.Visible = false;
                _dataEmpty.Visible = true;
                _dataEmpty.Glyph = "search";
                _dataEmpty.Title = "没有找到匹配的数据";
                _dataEmpty.Body = "试试更短的关键词，或清空搜索框查看全部数据。";
                _dataEmpty.Invalidate();
            }
            else
            {
                _dataList.Visible = true;
                _dataEmpty.Visible = false;
            }
        }

        private void ApplyFilter()
        {
            _dataList.SetFilter(_searchBox.SearchText);
            UpdateSummary();
            UpdateDataVisibility();
        }

        internal void ShowTab(string tab)
        {
            if (_disposed || IsDisposed) return;
            bool history = string.Equals(tab, "history", StringComparison.OrdinalIgnoreCase);
            _activeTab = history ? "history" : "data";
            _tabData.Active = !history;
            _tabHistory.Active = history;
            _dataPage.Visible = !history;
            _historyPage.Visible = history;
            if (history) _historyPage.BringToFront(); else _dataPage.BringToFront();
            _tabData.Invalidate();
            _tabHistory.Invalidate();
        }

        internal void SetStatus(string message, bool error)
        {
            if (_disposed || IsDisposed) return;
            _statusBanner.MessageText = message ?? "";
            _statusBanner.Visible = !string.IsNullOrEmpty(_statusBanner.MessageText);
            _statusBanner.BannerBackColor = error ? Theme.DangerSoft : Theme.PrimarySoft;
            _statusBanner.BannerTextColor = error ? Color.FromArgb(180, 35, 24) : Theme.PrimaryDark;
            _statusBanner.BannerDotColor = error ? Theme.Danger : Theme.Primary;
            _toolTip.SetToolTip(_statusBanner, _statusBanner.MessageText);
            LayoutPane();
        }

        private void ChooseWorkbook()
        {
            if (_addin == null) return;
            RunGuarded(delegate { _addin.ChooseWorkbookFromDialog(); });
        }

        private void OnSheetChosen(string sheetName)
        {
            if (_suppressSheetNotify || _addin == null) return;
            RunGuarded(delegate
            {
                _addin.ChangeSheetFromPane(sheetName);
                RefreshFromDocument();
                SetStatus("已选择工作表“" + sheetName + "”。点击“更新数据”导入或刷新文档。", false);
            });
        }

        private void UpdateData()
        {
            if (_addin == null) return;
            RunGuarded(delegate { _addin.RunUpdate(); });
        }

        private void OnDataDoubleClicked(object sender, DataDoubleClickEventArgs e)
        {
            if (_addin == null || e == null || e.Item == null) return;
            if (e.NameArea) LocateItem(e.Item);
            else InsertItem(e.Item);
        }

        private void OnDataColorApplyRequested(object sender, DataColorEventArgs e)
        {
            if (_addin == null || e == null || e.Item == null) return;
            Color color = e.Color;
            RunGuarded(delegate
            {
                _addin.SetFixedColor(e.Item.Id, color);
                SetStatus("已为“" + e.Item.Name + "”应用当前字体颜色并固定，不受突出显示和一键黑色控制。", false);
            });
        }

        private void OnDataColorPickerRequested(object sender, DataColorEventArgs e)
        {
            if (e == null || e.Item == null) return;
            PickFixedColor(e.Item, e.Color, e.ScreenPoint);
        }

        private Color GetDisplayColor(DataItem item)
        {
            var fixedColor = item.GetFixedColor();
            if (fixedColor.HasValue) return fixedColor.Value;
            Color actual;
            if (_referenceColors.TryGetValue(item.Id, out actual)) return actual;
            return Color.Black;
        }

        private void LocateItem(DataItem item)
        {
            RunGuarded(delegate
            {
                int previous;
                _lastOrdinals.TryGetValue(item.Id, out previous);
                LocateResult result = _addin.LocateNext(item.Id, previous);
                if (result.Found)
                {
                    _lastOrdinals[item.Id] = result.Ordinal;
                    SetStatus("已定位到“" + item.Name + "”的第 " + result.Ordinal + " / " + result.Total +
                              " 处使用位置。继续双击名称可查看下一处。", false);
                }
                else
                {
                    SetStatus(result.Message, false);
                }
            });
        }

        private void InsertItem(DataItem item)
        {
            RunGuarded(delegate { _addin.InsertDataFromPane(item.Id); });
        }

        private void OnDataContextRequested(object sender, DataContextEventArgs e)
        {
            if (_addin == null || e == null || e.Item == null) return;
            DataItem item = e.Item;
            var menu = new ContextMenuStrip
            {
                ShowImageMargin = false,
                Font = Theme.Font(9f),
                RenderMode = ToolStripRenderMode.System
            };
            var locate = new ToolStripMenuItem("定位使用位置");
            locate.Click += delegate { LocateItem(item); };
            menu.Items.Add(locate);
            var insert = new ToolStripMenuItem("在光标处插入");
            insert.Click += delegate { InsertItem(item); };
            menu.Items.Add(insert);
            menu.Items.Add(new ToolStripSeparator());
            var setColor = new ToolStripMenuItem(item.HasFixedColor ? "更改固定颜色…" : "设置固定颜色…");
            setColor.Click += delegate
            {
                Point screenPoint = e.ScreenPoint;
                try
                {
                    BeginInvoke(new Action(delegate { PickFixedColor(item, GetDisplayColor(item), screenPoint); }));
                }
                catch { }
            };
            menu.Items.Add(setColor);
            if (item.HasFixedColor)
            {
                var clearColor = new ToolStripMenuItem("清除固定颜色");
                clearColor.Click += delegate
                {
                    RunGuarded(delegate
                    {
                        _addin.SetFixedColor(item.Id, null);
                        SetStatus("已清除“" + item.Name + "”的固定颜色，并将它的引用恢复为黑色。", false);
                    });
                };
                menu.Items.Add(clearColor);
            }
            menu.Closed += delegate
            {
                try { BeginInvoke(new Action(delegate { try { menu.Dispose(); } catch { } })); }
                catch { }
            };
            menu.Show(e.ScreenPoint);
        }

        private void PickFixedColor(DataItem item, Color initialColor, Point screenPoint)
        {
            CloseActivePalette();
            ColorPaletteForm palette = new ColorPaletteForm(initialColor, screenPoint);
            palette.ColorSelected += delegate(object sender, ColorPaletteSelectedEventArgs args)
            {
                if (_addin == null || item == null || args == null) return;
                RunGuarded(delegate
                {
                    if (args.Automatic)
                    {
                        _addin.SetFixedColor(item.Id, null);
                        SetStatus("已为“" + item.Name + "”恢复自动字体颜色。", false);
                    }
                    else
                    {
                        _addin.SetFixedColor(item.Id, args.Color);
                        SetStatus("已为“" + item.Name + "”设置固定颜色。突出显示和一键黑色不会改变它。", false);
                    }
                });
            };
            palette.FormClosed += delegate
            {
                if (ReferenceEquals(_activePalette, palette)) _activePalette = null;
                try { palette.Dispose(); } catch { }
            };
            _activePalette = palette;
            try
            {
                IWin32Window owner = null;
                try
                {
                    if (_addin != null && _addin.WordApplication != null)
                    {
                        var window = _addin.WordApplication.ActiveWindow;
                        if (window != null) owner = new WindowOwner(new IntPtr(window.Hwnd));
                    }
                }
                catch { }
                if (owner != null)
                    palette.Show(owner);
                else
                {
                    palette.TopMost = true;
                    palette.Show();
                }
                palette.Activate();
            }
            catch (Exception ex)
            {
                if (ReferenceEquals(_activePalette, palette)) _activePalette = null;
                try { palette.Dispose(); } catch { }
                if (_addin != null) _addin.HandleUiException("ShowColorPalette", ex);
            }
        }

        private void CloseActivePalette()
        {
            ColorPaletteForm palette = _activePalette;
            _activePalette = null;
            if (palette == null) return;
            try
            {
                if (!palette.IsDisposed)
                {
                    palette.Close();
                    palette.Dispose();
                }
            }
            catch { }
        }

        private sealed class WindowOwner : IWin32Window
        {
            public IntPtr Handle { get; private set; }
            public WindowOwner(IntPtr handle) { Handle = handle; }
        }

        private void OnHistoryChangeClicked(object sender, HistoryChangeClickedEventArgs e)
        {
            if (e == null || e.Change == null) return;
            if (!string.IsNullOrEmpty(_searchBox.SearchText)) _searchBox.Clear();
            ShowTab("data");
            _dataList.SelectById(e.Change.DataId);
            SetStatus("已定位到数据卡片“" + e.Change.Name + "”。双击名称可查看它在文档中的使用位置。", false);
        }

        private void RunGuarded(Action action)
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                if (_addin != null) _addin.HandleUiException("TaskPane", ex);
                else MessageBox.Show(ex.Message, "数据穿梭", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _disposed = true;
                CloseActivePalette();
                try { if (_toolTip != null) _toolTip.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
