using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Parser.Core;
using Parser.Core.Models;

namespace Parser.UI
{
    public class MainForm : Form
    {
        private readonly ParserService _service = new ParserService();

        private readonly ToolStrip _toolStrip;
        private readonly ToolStripButton _openButton;
        private readonly ToolStripButton _closeTabButton;
        private readonly ToolStripLabel _statusLabel;
        private readonly TabControl _tabs;

        public MainForm()
        {
            Text = "Data Parser & Viewer";
            Width = 1280;
            Height = 720;
            StartPosition = FormStartPosition.CenterScreen;

            _toolStrip = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden };
            _openButton = new ToolStripButton("Открыть файл(ы)…");
            _openButton.Click += OnOpenClick;
            _closeTabButton = new ToolStripButton("Закрыть вкладку");
            _closeTabButton.Click += OnCloseTabClick;
            _statusLabel = new ToolStripLabel("Готов к работе.");
            _toolStrip.Items.Add(_openButton);
            _toolStrip.Items.Add(_closeTabButton);
            _toolStrip.Items.Add(new ToolStripSeparator());
            _toolStrip.Items.Add(_statusLabel);

            _tabs = new TabControl
            {
                Dock = DockStyle.Fill,
                Alignment = TabAlignment.Top,
                AllowDrop = true
            };
            _tabs.DragEnter += OnTabsDragEnter;
            _tabs.DragDrop += OnTabsDragDrop;

            Controls.Add(_tabs);
            Controls.Add(_toolStrip);

            AllowDrop = true;
            DragEnter += OnTabsDragEnter;
            DragDrop += OnTabsDragDrop;
        }

        private void OnOpenClick(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Filter = "Поддерживаемые (*.txt;*.xls;*.xlsx)|*.txt;*.xls;*.xlsx|Все файлы (*.*)|*.*";
                dialog.Multiselect = true;
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                foreach (var file in dialog.FileNames) LoadFile(file);
            }
        }

        private void OnCloseTabClick(object sender, EventArgs e)
        {
            if (_tabs.SelectedTab != null)
                _tabs.TabPages.Remove(_tabs.SelectedTab);
        }

        private void OnTabsDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effect = DragDropEffects.Copy;
        }

        private void OnTabsDragDrop(object sender, DragEventArgs e)
        {
            var files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files == null) return;
            foreach (var file in files) LoadFile(file);
        }

        private void LoadFile(string filePath)
        {
            _statusLabel.Text = "Парсинг: " + Path.GetFileName(filePath);
            Application.DoEvents();
            var result = _service.Parse(filePath);
            var page = BuildTabPage(filePath, result);
            _tabs.TabPages.Add(page);
            _tabs.SelectedTab = page;
            _statusLabel.Text = string.Format("{0}: записей {1}, ошибок {2}",
                Path.GetFileName(filePath), result.Payments?.Length ?? 0, result.Errors?.Length ?? 0);
        }

        private static TabPage BuildTabPage(string filePath, ParseResult result)
        {
            var page = new TabPage(Path.GetFileName(filePath)) { ToolTipText = filePath };

            var container = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3
            };
            container.RowStyles.Add(new RowStyle(SizeType.Absolute, 32f));
            container.RowStyles.Add(new RowStyle(SizeType.Percent, 70f));
            container.RowStyles.Add(new RowStyle(SizeType.Percent, 30f));

            var header = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(6, 0, 0, 0),
                Text = string.Format(
                    "Парсер: {0}   •   Записей: {1}   •   Ошибок: {2}",
                    result.ParserName ?? "(unknown)",
                    result.Payments?.Length ?? 0,
                    result.Errors?.Length ?? 0)
            };
            container.Controls.Add(header, 0, 0);

            var payments = BuildPaymentsGrid(result.Payments ?? new Payment[0]);
            container.Controls.Add(payments, 0, 1);

            var errors = BuildErrorsGrid(result.Errors ?? new ParseError[0]);
            container.Controls.Add(errors, 0, 2);

            page.Controls.Add(container);
            return page;
        }

        private static DataGridView BuildPaymentsGrid(IEnumerable<Payment> payments)
        {
            var grid = MakeGrid();
            grid.Columns.Add(Col("№", 40));
            grid.Columns.Add(Col("Дата операции", 110));
            grid.Columns.Add(Col("Дебет", 110));
            grid.Columns.Add(Col("Кредит", 110));
            grid.Columns.Add(Col("№ документа", 100));
            grid.Columns.Add(Col("Дата документа", 110));
            grid.Columns.Add(Col("Плательщик", 260));
            grid.Columns.Add(Col("Получатель", 260));
            grid.Columns.Add(Col("Назначение", 320));
            grid.Columns.Add(Col("Валюта", 60));

            int idx = 1;
            foreach (var p in payments)
            {
                grid.Rows.Add(
                    idx++,
                    p.OperationDate?.ToString("dd.MM.yyyy") ?? "",
                    FormatAmount(p.Debit),
                    FormatAmount(p.Credit),
                    p.DocumentNumber ?? "",
                    p.DocumentDate?.ToString("dd.MM.yyyy") ?? "",
                    p.Payer?.ToDisplayString() ?? "",
                    p.Recipient?.ToDisplayString() ?? "",
                    p.Purpose ?? "",
                    p.Currency ?? "");
            }
            return grid;
        }

        private static DataGridView BuildErrorsGrid(IEnumerable<ParseError> errors)
        {
            var grid = MakeGrid();
            grid.DefaultCellStyle.BackColor = Color.MistyRose;
            grid.Columns.Add(Col("Строка", 60));
            grid.Columns.Add(Col("Столбец", 60));
            grid.Columns.Add(Col("Сообщение", 480));
            grid.Columns.Add(Col("Исходное значение", 360));
            foreach (var err in errors)
                grid.Rows.Add(err.Row, err.Column, err.Message ?? "", err.RawValue ?? "");
            return grid;
        }

        private static DataGridView MakeGrid()
        {
            return new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
                DefaultCellStyle = { WrapMode = DataGridViewTriState.True }
            };
        }

        private static DataGridViewTextBoxColumn Col(string header, int width)
        {
            return new DataGridViewTextBoxColumn
            {
                HeaderText = header,
                Width = width,
                SortMode = DataGridViewColumnSortMode.Automatic
            };
        }

        private static string FormatAmount(decimal? value)
        {
            if (!value.HasValue) return "";
            return value.Value.ToString("N2", System.Globalization.CultureInfo.GetCultureInfo("ru-RU"));
        }
    }
}
