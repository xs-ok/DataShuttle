using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace DataShuttle.UI
{
    internal sealed class TableStyleConfigDialog : Form
    {
        private static readonly string[] ChineseFonts =
        {
            "宋体", "黑体", "微软雅黑", "等线", "楷体", "仿宋", "仿宋_GB2312", "楷体_GB2312",
            "华文中宋", "华文仿宋", "华文楷体", "思源黑体", "思源宋体", "方正小标宋简体", "方正仿宋_GBK", "方正黑体_GBK"
        };
        private static readonly string[] WesternFonts =
        {
            "Times New Roman", "Arial", "Calibri", "Cambria", "Georgia", "Verdana",
            "Tahoma", "Segoe UI", "Consolas", "Courier New"
        };
        private static readonly Dictionary<string, double> ChineseSizes = new Dictionary<string, double>(StringComparer.Ordinal)
        {
            { "初号", 42 }, { "小初", 36 }, { "一号", 26 }, { "小一", 24 }, { "二号", 22 }, { "小二", 18 },
            { "三号", 16 }, { "小三", 15 }, { "四号", 14 }, { "小四", 12 }, { "五号", 10.5 }, { "小五", 9 },
            { "六号", 7.5 }, { "小六", 6.5 }, { "七号", 5.5 }, { "八号", 5 }
        };
        private static readonly string[] SizeOptions =
        {
            "初号（42磅）", "小初（36磅）", "一号（26磅）", "小一（24磅）", "二号（22磅）", "小二（18磅）",
            "三号（16磅）", "小三（15磅）", "四号（14磅）", "小四（12磅）", "五号（10.5磅）", "小五（9磅）",
            "六号（7.5磅）", "小六（6.5磅）", "七号（5.5磅）", "八号（5磅）",
            "8磅", "9磅", "10磅", "10.5磅", "11磅", "12磅", "14磅", "16磅", "18磅", "20磅", "22磅", "24磅", "26磅", "28磅", "36磅", "42磅"
        };
        private static readonly string[] AlignLabels = { "左上", "中上", "右上", "左中", "居中", "右中", "左下", "中下", "右下" };
        private static readonly string[] AlignCodes =
        {
            "left-top", "center-top", "right-top", "left-center", "center-center",
            "right-center", "left-bottom", "center-bottom", "right-bottom"
        };

        private readonly TextBox _rowHeight = new TextBox();
        private readonly ComboBox _headerChinese = MakeCombo(ChineseFonts);
        private readonly ComboBox _headerWestern = MakeCombo(WesternFonts);
        private readonly ComboBox _headerSize = MakeCombo(SizeOptions);
        private readonly ComboBox _bodyChinese = MakeCombo(ChineseFonts);
        private readonly ComboBox _bodyWestern = MakeCombo(WesternFonts);
        private readonly ComboBox _bodySize = MakeCombo(SizeOptions);
        private readonly RadioButton _headerBoldOn, _headerBoldOff, _bodyBoldOn, _bodyBoldOff;
        private readonly RadioButton _repeatOn, _repeatOff, _threeLineOn, _threeLineOff;
        private readonly Dictionary<string, DialogRoundedButton> _alignmentButtons = new Dictionary<string, DialogRoundedButton>(StringComparer.Ordinal);
        private string _cellAlignment;

        public TableStyleConfig Result { get; private set; }

        public TableStyleConfigDialog(TableStyleConfig current)
        {
            TableStyleConfig config = TableStyleConfigStore.Normalize(current);
            Text = "表格样式配置";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.None;
            Font = Theme.Font(10f);
            BackColor = Theme.Background;
            // Compute the DPI-scaled size once from the active screen, then cap it
            // to the available working area so small screens/large zoom factors
            // get scrollbars instead of a window clipped off the desktop.
            Rectangle workArea = Screen.FromPoint(Cursor.Position).WorkingArea;
            int preferredWidth = Theme.Px(700);
            int preferredHeight = Theme.Px(740);
            int maxWidth = Math.Max(Theme.Px(360), workArea.Width - Theme.Px(48));
            int maxHeight = Math.Max(Theme.Px(300), workArea.Height - Theme.Px(80));
            int clientWidth = Math.Min(preferredWidth, maxWidth);
            int clientHeight = Math.Min(preferredHeight, maxHeight);
            ClientSize = new Size(clientWidth, clientHeight);

            var content = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Theme.Background
            };
            int stackWidth = preferredWidth - Theme.Px(36) - Theme.Px(20);
            var stack = new TableLayoutPanel
            {
                Location = new Point(Theme.Px(18), Theme.Px(14)),
                Size = new Size(stackWidth, Theme.Px(100)),
                AutoSize = false,
                ColumnCount = 1,
                BackColor = Theme.Background
            };
            stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            content.Controls.Add(stack);

            var alignPanel = BuildAlignmentPanel();
            TableLayoutPanel table;
            int row;
            AddCard(stack, "表格", out table, out row, 3, Theme.Px(56));
            AddRow(table, ref row, "表格高度（厘米）", _rowHeight, delegate { _rowHeight.Text = ""; });
            AddRow(table, ref row, "表格内文字对齐", alignPanel, delegate { _cellAlignment = null; UpdateAlignmentButtons(); });
            AddRow(table, ref row, "三线格", BuildRadioPair("启用三线格", "所有框线", out _threeLineOn, out _threeLineOff),
                delegate { SetRadio(_threeLineOn, _threeLineOff, null); });

            AddCard(stack, "标题字体样式", out table, out row, 4);
            AddRow(table, ref row, "中文字体", _headerChinese, delegate { _headerChinese.Text = ""; });
            AddRow(table, ref row, "西文字体", _headerWestern, delegate { _headerWestern.Text = ""; });
            AddRow(table, ref row, "字号", _headerSize, delegate { _headerSize.Text = ""; });
            AddRow(table, ref row, "加粗", BuildBoldPair(_headerBoldOn = CreateRadio("加粗"), _headerBoldOff = CreateRadio("不加粗")),
                delegate { SetRadio(_headerBoldOn, _headerBoldOff, null); });

            AddCard(stack, "正文字体样式", out table, out row, 4);
            AddRow(table, ref row, "中文字体", _bodyChinese, delegate { _bodyChinese.Text = ""; });
            AddRow(table, ref row, "西文字体", _bodyWestern, delegate { _bodyWestern.Text = ""; });
            AddRow(table, ref row, "字号", _bodySize, delegate { _bodySize.Text = ""; });
            AddRow(table, ref row, "加粗", BuildBoldPair(_bodyBoldOn = CreateRadio("加粗"), _bodyBoldOff = CreateRadio("不加粗")),
                delegate { SetRadio(_bodyBoldOn, _bodyBoldOff, null); });

            AddCard(stack, "标题行", out table, out row, 1);
            AddRow(table, ref row, "重复标题行", BuildRadioPair("重复标题行", "不重复标题行", out _repeatOn, out _repeatOff),
                delegate { SetRadio(_repeatOn, _repeatOff, null); });

            var hint = new Label
            {
                AutoSize = true,
                Text = "未配置的项目在“样式调整”时保持原样式；表格高度按所有行的最小高度应用。",
                ForeColor = Theme.TextSecondary,
                Font = Theme.Font(8.8f),
                BackColor = Theme.Background,
                Margin = new Padding(Theme.Px(6), Theme.Px(4), 0, Theme.Px(8))
            };
            stack.RowStyles.Add(new RowStyle(SizeType.Absolute, Theme.Px(32)));
            stack.Controls.Add(hint, 0, stack.RowStyles.Count - 1);
            int stackHeight = 0;
            foreach (RowStyle style in stack.RowStyles) stackHeight += (int)style.Height;
            stack.Height = stackHeight;
            content.AutoScrollMinSize = new Size(stackWidth + Theme.Px(36), stackHeight + Theme.Px(28));

            var footer = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                ColumnCount = 3,
                RowCount = 1,
                AutoSize = false,
                Height = Theme.Px(58),
                Padding = new Padding(Theme.Px(18), Theme.Px(10), Theme.Px(18), Theme.Px(12)),
                BackColor = Color.White,
                Margin = new Padding(0)
            };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.Paint += delegate(object sender, PaintEventArgs e)
            {
                using (var pen = new Pen(Theme.Border)) e.Graphics.DrawLine(pen, 0, 0, footer.Width, 0);
            };
            var save = MakeButton("保存", true);
            var cancel = MakeButton("取消", false);
            var clearAll = MakeButton("全部清空", false);
            clearAll.Anchor = AnchorStyles.Left;
            cancel.Anchor = AnchorStyles.Right;
            save.Anchor = AnchorStyles.Right;
            save.Click += SaveClick;
            cancel.Click += delegate { DialogResult = DialogResult.Cancel; Close(); };
            clearAll.Click += delegate { ClearAll(); };
            footer.Controls.Add(clearAll, 0, 0);
            footer.Controls.Add(cancel, 1, 0);
            footer.Controls.Add(save, 2, 0);

            Controls.Add(content);
            Controls.Add(footer);
            LoadFields(config);
            UpdateAlignmentButtons();
            AcceptButton = save;
            CancelButton = cancel;
        }

        private static ComboBox MakeCombo(string[] items)
        {
            var combo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown };
            combo.Items.AddRange(items);
            return combo;
        }

        private static RadioButton CreateRadio(string text)
        {
            return new RadioButton { Text = text, AutoSize = true, Checked = false, Margin = new Padding(0, 0, Theme.Px(12), 0) };
        }

        private static FlowLayoutPanel BuildBoldPair(RadioButton on, RadioButton off)
        {
            var panel = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = new Padding(0) };
            panel.Controls.Add(on);
            panel.Controls.Add(off);
            return panel;
        }

        private static FlowLayoutPanel BuildRadioPair(string onText, string offText, out RadioButton on, out RadioButton off)
        {
            on = CreateRadio(onText);
            off = CreateRadio(offText);
            var panel = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = new Padding(0) };
            panel.Controls.Add(on);
            panel.Controls.Add(off);
            return panel;
        }

        private TableLayoutPanel BuildAlignmentPanel()
        {
            var grid = new TableLayoutPanel { ColumnCount = 3, RowCount = 3, AutoSize = true, Margin = new Padding(0) };
            for (int i = 0; i < 9; i++)
            {
                string code = AlignCodes[i];
                var button = new DialogRoundedButton
                {
                    Text = AlignLabels[i],
                    Tag = code,
                    AutoSize = true,
                    MinimumSize = new Size(Theme.Px(70), Theme.Px(28)),
                    CornerRadius = Theme.Px(5),
                    Margin = new Padding(0, 0, Theme.Px(4), Theme.Px(4)),
                    Cursor = Cursors.Hand
                };
                button.Click += delegate
                {
                    _cellAlignment = code;
                    UpdateAlignmentButtons();
                };
                grid.Controls.Add(button, i % 3, i / 3);
                _alignmentButtons[code] = button;
            }
            return grid;
        }

        private void UpdateAlignmentButtons()
        {
            foreach (KeyValuePair<string, DialogRoundedButton> pair in _alignmentButtons)
            {
                bool selected = string.Equals(pair.Key, _cellAlignment, StringComparison.Ordinal);
                pair.Value.Selected = selected;
                pair.Value.Invalidate();
            }
        }

        private static void AddCard(TableLayoutPanel stack, string title, out TableLayoutPanel table, out int row,
                                    int rowCount, int extraHeight = 0)
        {
            int cardHeight = Theme.Px(28) + rowCount * Theme.Px(44) + extraHeight + Theme.Px(18);
            var card = new CardPanel
            {
                BackColor = Theme.Background,
                CardColor = Theme.Surface,
                CardBorderColor = Theme.Border,
                CornerRadius = 10,
                AutoSize = false,
                Dock = DockStyle.Top,
                Height = cardHeight,
                Padding = new Padding(Theme.Px(12), Theme.Px(9), Theme.Px(12), Theme.Px(9)),
                Margin = new Padding(0, 0, 0, Theme.Px(10))
            };
            table = new TableLayoutPanel
            {
                AutoSize = false,
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                BackColor = Theme.Surface,
                Margin = new Padding(0)
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Theme.Px(190)));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Theme.Px(72)));
            var titleLabel = new Label
            {
                Text = title,
                AutoSize = true,
                Font = Theme.Font(10.2f, FontStyle.Bold),
                ForeColor = Theme.PrimaryDark,
                BackColor = Theme.Surface,
                Margin = new Padding(Theme.Px(6), 0, 0, Theme.Px(6))
            };
            table.Controls.Add(titleLabel, 0, 0);
            table.SetColumnSpan(titleLabel, 3);
            row = 1;
            card.Controls.Add(table);
            stack.RowStyles.Add(new RowStyle(SizeType.Absolute, cardHeight + Theme.Px(10)));
            stack.Controls.Add(card, 0, stack.RowStyles.Count - 1);
        }

        private static void AddSection(TableLayoutPanel layout, ref int row, string title)
        {
            var label = new Label
            {
                Text = title,
                AutoSize = true,
                Font = Theme.Font(10.2f, FontStyle.Bold),
                ForeColor = Theme.PrimaryDark,
                Margin = new Padding(Theme.Px(6), Theme.Px(row == 0 ? 0 : 14), 0, Theme.Px(4))
            };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(label, 0, row);
            layout.SetColumnSpan(label, 3);
            row++;
        }

        private static void AddRow(TableLayoutPanel layout, ref int row, string labelText, Control control, EventHandler onClear)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var label = new Label
            {
                Text = labelText,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(Theme.Px(6), Theme.Px(8), Theme.Px(8), Theme.Px(8))
            };
            control.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            control.Margin = new Padding(0, Theme.Px(5), Theme.Px(8), Theme.Px(5));
            if (control is TextBox || control is ComboBox) control.MinimumSize = new Size(Theme.Px(80), Theme.Px(30));
            layout.Controls.Add(label, 0, row);
            layout.Controls.Add(control, 1, row);
            if (onClear != null)
            {
                var clear = new DialogRoundedButton
                {
                    Text = "清空",
                    AutoSize = true,
                    MinimumSize = new Size(Theme.Px(56), Theme.Px(28)),
                    CornerRadius = Theme.Px(5),
                    Anchor = AnchorStyles.Left,
                    Margin = new Padding(0, Theme.Px(5), 0, Theme.Px(5))
                };
                clear.Click += onClear;
                layout.Controls.Add(clear, 2, row);
            }
            row++;
        }

        private static DialogRoundedButton MakeButton(string text, bool primary)
        {
            var button = new DialogRoundedButton
            {
                Text = text,
                AutoSize = true,
                MinimumSize = new Size(Theme.Px(96), Theme.Px(36)),
                Primary = primary,
                CornerRadius = Theme.Px(6),
                Margin = new Padding(Theme.Px(6), 0, 0, 0)
            };
            return button;
        }

        private static void SetRadio(RadioButton on, RadioButton off, bool? value)
        {
            on.Checked = value == true;
            off.Checked = value == false;
        }

        private static bool? RadioValue(RadioButton on, RadioButton off)
        {
            if (on.Checked == off.Checked) return null;
            return on.Checked;
        }

        private void LoadFields(TableStyleConfig config)
        {
            _rowHeight.Text = config.rowHeightCm.HasValue
                ? config.rowHeightCm.Value.ToString("0.###", CultureInfo.InvariantCulture) : "";
            _cellAlignment = string.IsNullOrWhiteSpace(config.cellAlignment) ? null : config.cellAlignment;
            LoadFont(_headerChinese, _headerWestern, _headerSize, _headerBoldOn, _headerBoldOff, config.headerFont);
            LoadFont(_bodyChinese, _bodyWestern, _bodySize, _bodyBoldOn, _bodyBoldOff, config.bodyFont);
            SetRadio(_repeatOn, _repeatOff, config.repeatHeader);
            SetRadio(_threeLineOn, _threeLineOff, config.threeLineTable);
        }

        private static void LoadFont(ComboBox chinese, ComboBox western, ComboBox size,
                                     RadioButton boldOn, RadioButton boldOff, TableStyleFontConfig config)
        {
            chinese.Text = config != null && config.chinese != null ? config.chinese : "";
            western.Text = config != null && config.western != null ? config.western : "";
            size.Text = config != null && config.sizePt.HasValue ? FormatSize(config.sizePt.Value) : "";
            if (config != null && config.bold.HasValue) SetRadio(boldOn, boldOff, config.bold.Value);
            else SetRadio(boldOn, boldOff, null);
        }

        private static string FormatSize(double value)
        {
            foreach (KeyValuePair<string, double> pair in ChineseSizes)
            {
                if (Math.Abs(pair.Value - value) < 0.01)
                    return pair.Key + "（" + value.ToString("0.##", CultureInfo.InvariantCulture) + "磅）";
            }
            return value.ToString("0.##", CultureInfo.InvariantCulture) + "磅";
        }

        private static bool TryParseSize(string text, out double? value)
        {
            value = null;
            string input = (text ?? "").Trim();
            if (input.Length == 0) return true;
            string compact = input.Replace(" ", "").Replace("（", "(").Replace("）", ")");
            foreach (KeyValuePair<string, double> pair in ChineseSizes)
            {
                if (compact == pair.Key || compact.StartsWith(pair.Key + "(", StringComparison.Ordinal))
                {
                    value = pair.Value;
                    return true;
                }
            }
            string numbers = Regex.Replace(compact, @"[^0-9.\-]", "");
            double parsed;
            if (double.TryParse(numbers, NumberStyles.Float, CultureInfo.InvariantCulture, out parsed) && parsed > 0)
            {
                value = parsed;
                return true;
            }
            return false;
        }

        private void ClearFont(ComboBox chinese, ComboBox western, ComboBox size,
                               RadioButton boldOn, RadioButton boldOff)
        {
            chinese.Text = "";
            western.Text = "";
            size.Text = "";
            SetRadio(boldOn, boldOff, null);
        }

        private void ClearAll()
        {
            _rowHeight.Text = "";
            _cellAlignment = null;
            UpdateAlignmentButtons();
            ClearFont(_headerChinese, _headerWestern, _headerSize, _headerBoldOn, _headerBoldOff);
            ClearFont(_bodyChinese, _bodyWestern, _bodySize, _bodyBoldOn, _bodyBoldOff);
            SetRadio(_repeatOn, _repeatOff, null);
            SetRadio(_threeLineOn, _threeLineOff, null);
        }

        private void SaveClick(object sender, EventArgs e)
        {
            TableStyleConfig config = ReadFields();
            if (config == null) return;
            Result = config;
            DialogResult = DialogResult.OK;
            Close();
        }

        private TableStyleConfig ReadFields()
        {
            var config = new TableStyleConfig();
            string height = _rowHeight.Text.Trim();
            if (height.Length > 0)
            {
                double value;
                if (!double.TryParse(height, NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
                    !double.TryParse(height, out value))
                {
                    ShowInvalid("表格高度必须是大于 0 的数字。");
                    return null;
                }
                if (value <= 0)
                {
                    ShowInvalid("表格高度必须大于 0。");
                    return null;
                }
                config.rowHeightCm = value;
            }
            config.cellAlignment = _cellAlignment;
            config.headerFont = ReadFont(_headerChinese, _headerWestern, _headerSize, _headerBoldOn, _headerBoldOff);
            if (config.headerFont == null) return null;
            config.bodyFont = ReadFont(_bodyChinese, _bodyWestern, _bodySize, _bodyBoldOn, _bodyBoldOff);
            if (config.bodyFont == null) return null;
            config.repeatHeader = RadioValue(_repeatOn, _repeatOff);
            config.threeLineTable = RadioValue(_threeLineOn, _threeLineOff);
            return TableStyleConfigStore.Normalize(config);
        }

        private TableStyleFontConfig ReadFont(ComboBox chinese, ComboBox western, ComboBox size,
                                              RadioButton boldOn, RadioButton boldOff)
        {
            var font = new TableStyleFontConfig();
            font.chinese = string.IsNullOrWhiteSpace(chinese.Text) ? null : chinese.Text.Trim();
            font.western = string.IsNullOrWhiteSpace(western.Text) ? null : western.Text.Trim();
            double? parsedSize;
            if (!TryParseSize(size.Text, out parsedSize))
            {
                ShowInvalid("字号格式不正确。可输入“小四”、“11磅”或直接输入数字（单位：磅）。");
                return null;
            }
            font.sizePt = parsedSize;
            font.bold = RadioValue(boldOn, boldOff);
            return font;
        }

        private void ShowInvalid(string message)
        {
            MessageBox.Show(this, message, "表格样式配置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
