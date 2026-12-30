using System;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using BvpNot.Core;

namespace BvpNot.App
{
    public sealed class MainForm : Form
    {
        private readonly IMergeService mergeService;
        private readonly TabControl tabs = new TabControl();
        private readonly TabPage bvpPage = new TabPage("БВП");
        private readonly TabPage notPage = new TabPage("НОТ");
        private readonly TextBox bvpPath = new TextBox();
        private readonly TextBox notPath = new TextBox();
        private readonly Button mergeButton = new Button();
        private readonly LinkLabel openResults = new LinkLabel();
        private readonly Label summary = new Label();
        private readonly DataGridView diagnostics = new DataGridView();
        private bool merging;

        public MainForm(IMergeService mergeService)
        {
            this.mergeService = mergeService ?? throw new ArgumentNullException(nameof(mergeService));
            Text = "БВП и НОТ — сведение реестров";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(780, 540);
            Size = new Size(980, 680);
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.FromArgb(245, 247, 250);

            var menu = new MenuStrip();
            var about = new ToolStripMenuItem("О программе");
            about.Click += (s, e) => ShowAbout();
            menu.Items.Add(about);
            MainMenuStrip = menu;
            Controls.Add(menu);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(22, 12, 22, 18), ColumnCount = 1, RowCount = 3 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 75));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 195));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            Controls.Add(layout);
            layout.BringToFront();
            menu.BringToFront();

            var heading = new Label { Text = "Сведение реестров", Font = new Font("Segoe UI Semibold", 19F), ForeColor = Color.FromArgb(32, 48, 68), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            layout.Controls.Add(heading, 0, 0);

            tabs.Dock = DockStyle.Fill;
            tabs.TabPages.Add(bvpPage);
            tabs.TabPages.Add(notPage);
            BuildTab(bvpPage, bvpPath, "БВП");
            BuildTab(notPage, notPath, "НОТ");
            layout.Controls.Add(tabs, 0, 1);

            var resultPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(0, 12, 0, 0) };
            resultPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
            resultPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            var top = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 115));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
            summary.Text = "Выберите папку с исходными файлами и запустите сведение.";
            summary.Dock = DockStyle.Fill;
            summary.TextAlign = ContentAlignment.MiddleLeft;
            summary.ForeColor = Color.FromArgb(65, 78, 95);
            summary.AutoEllipsis = false;
            openResults.Text = "Открыть результаты";
            openResults.Dock = DockStyle.Fill;
            openResults.TextAlign = ContentAlignment.MiddleCenter;
            openResults.LinkClicked += (s, e) => OpenResultsFolder();
            openResults.Enabled = false;
            mergeButton.Text = "Свести";
            mergeButton.Dock = DockStyle.Fill;
            mergeButton.Margin = new Padding(8, 6, 0, 6);
            mergeButton.FlatStyle = FlatStyle.Flat;
            mergeButton.BackColor = Color.FromArgb(34, 105, 170);
            mergeButton.ForeColor = Color.White;
            mergeButton.FlatAppearance.BorderSize = 0;
            mergeButton.Click += async (s, e) => await RunMergeAsync();
            top.Controls.Add(summary, 0, 0);
            top.Controls.Add(openResults, 1, 0);
            top.Controls.Add(mergeButton, 2, 0);
            resultPanel.Controls.Add(top, 0, 0);

            diagnostics.Dock = DockStyle.Fill;
            diagnostics.ReadOnly = true;
            diagnostics.AllowUserToAddRows = false;
            diagnostics.AllowUserToDeleteRows = false;
            diagnostics.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            diagnostics.BackgroundColor = Color.White;
            diagnostics.RowHeadersVisible = false;
            diagnostics.Columns.Add("Person", "ФИО");
            diagnostics.Columns.Add("Material", "Материал");
            diagnostics.Columns.Add("Department", "Отдел");
            diagnostics.Columns.Add("Source", "Источник");
            diagnostics.Columns.Add("Correction", "Исправление");
            diagnostics.Columns[0].FillWeight = 105;
            diagnostics.Columns[1].FillWeight = 90;
            diagnostics.Columns[2].FillWeight = 85;
            diagnostics.Columns[3].FillWeight = 110;
            diagnostics.Columns[4].FillWeight = 150;
            diagnostics.Columns[3].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            diagnostics.Columns[4].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            resultPanel.Controls.Add(diagnostics, 0, 1);
            layout.Controls.Add(resultPanel, 0, 2);
        }

        private void BuildTab(TabPage page, TextBox pathBox, string kind)
        {
            page.BackColor = Color.White;
            var panel = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(18), ColumnCount = 3, RowCount = 3 };
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.Controls.Add(panel);
            var title = new Label { Text = kind + " — папка исходных файлов", Dock = DockStyle.Fill, ForeColor = Color.FromArgb(32, 48, 68), Font = new Font("Segoe UI Semibold", 11F), TextAlign = ContentAlignment.MiddleLeft };
            panel.Controls.Add(title, 0, 0);
            panel.SetColumnSpan(title, 3);
            var label = new Label { Text = "Папка", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            panel.Controls.Add(label, 0, 1);
            pathBox.ReadOnly = true;
            pathBox.Dock = DockStyle.Fill;
            pathBox.Margin = new Padding(0, 4, 8, 4);
            panel.Controls.Add(pathBox, 1, 1);
            var browse = new Button { Text = "Обзор…", Dock = DockStyle.Fill, Margin = new Padding(0, 3, 0, 3) };
            browse.Click += (s, e) => ChooseFolder(pathBox);
            panel.Controls.Add(browse, 2, 1);
            var hint = new Label { Text = "По умолчанию используется папка рядом с программой. Выходные файлы сохраняются в отдельную папку «Результаты» рядом с выбранной входной папкой.", Dock = DockStyle.Fill, ForeColor = Color.Gray, TextAlign = ContentAlignment.TopLeft, Padding = new Padding(0, 8, 0, 0) };
            panel.Controls.Add(hint, 0, 2);
            panel.SetColumnSpan(hint, 3);
            pathBox.Text = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, kind);
        }

        private static void ChooseFolder(TextBox target)
        {
            var selected = FolderPicker.Pick(null, target.Text, "Выберите папку с исходными файлами");
            if (!string.IsNullOrWhiteSpace(selected))
            {
                target.Text = selected;
            }
        }

        private async Task RunMergeAsync()
        {
            if (merging) return;
            merging = true;
            mergeButton.Enabled = false;
            openResults.Enabled = false;
            diagnostics.Rows.Clear();
            try
            {
                var input = tabs.SelectedTab == bvpPage ? bvpPath.Text : notPath.Text;
                if (!Directory.Exists(input))
                {
                    MessageBox.Show(this, "Выбранная папка не существует. Проверьте путь или выберите другую папку.", "Папка не найдена", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                summary.Text = "Выполняется сведение…";
                var kind = tabs.SelectedTab == bvpPage ? RegisterKind.Bvp : RegisterKind.Not;
                var parent = Directory.GetParent(input);
                var output = Path.Combine(parent == null ? input : parent.FullName, "Результаты");
                var result = await Task.Run(() => mergeService.Merge(kind, input, output));
                if (result == null) throw new InvalidOperationException("Служба сведения вернула пустой результат.");
                foreach (var item in result.Diagnostics)
                {
                    var source = item.File ?? "";
                    if (!string.IsNullOrWhiteSpace(item.Sheet)) source += " · " + item.Sheet;
                    if (item.Row.HasValue) source += " · строка " + item.Row.Value;
                    if (!string.IsNullOrWhiteSpace(item.Cell)) source += " · " + item.Cell;
                    diagnostics.Rows.Add(item.Person ?? "", item.Material ?? "", item.Department ?? "", source, item.Message ?? "");
                }
                var completeness = result.IsComplete ? "Сведение завершено." : "НЕПОЛНЫЙ РЕЗУЛЬТАТ — сведение не завершено полностью.";
                summary.Text = string.Format("{0} Файлов: {1}/{2}; строк источника: {3}; строк результата: {4}; замечаний: {5}", completeness, result.FilesRead, result.FilesFound, result.SourceRows, result.OutputRows, result.Diagnostics.Count);
                openResults.Enabled = Directory.Exists(output);
            }
            catch (Exception ex)
            {
                summary.Text = "Ошибка при сведении. Результат не подтверждён как полный.";
                MessageBox.Show(this, ex.Message, "Ошибка сведения", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                merging = false;
                mergeButton.Enabled = true;
            }
        }

        private void OpenResultsFolder()
        {
            var input = tabs.SelectedTab == bvpPage ? bvpPath.Text : notPath.Text;
            try
            {
                var parent = Directory.GetParent(input);
                var output = Path.Combine(parent == null ? input : parent.FullName, "Результаты");
                if (Directory.Exists(output))
                    System.Diagnostics.Process.Start("explorer.exe", output);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Не удалось открыть папку результатов", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (merging)
            {
                e.Cancel = true;
                MessageBox.Show(this, "Дождитесь завершения сведения и сохранения результатов.", "Сведение выполняется", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            base.OnFormClosing(e);
        }

        private void ShowAbout()
        {
            using (var form = new Form { Text = "О программе", FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false, ClientSize = new Size(520, 145), Font = Font })
            {
                var text = new Label { AutoSize = false, Dock = DockStyle.Top, Height = 85, Padding = new Padding(14), Text = "Разработчик — старший следователь-криминалист отдела криминалистики СУ СК России по Ростовской области майор юстиции Гайнутдинов С.И. По вопросам обращаться в мессенджер MAX" };
                var link = new LinkLabel { Text = "Открыть MAX", AutoSize = true, Left = 14, Top = 100 };
                link.Links.Add(0, link.Text.Length, "https://max.ru/u/f9LHodD0cOLb-C2J5nHQRwUNHoiGdkwYDISsh_pfoGt6_UnKDzJzkrKoLg0");
                link.LinkClicked += (s, e) => System.Diagnostics.Process.Start(e.Link.LinkData.ToString());
                form.Controls.Add(text);
                form.Controls.Add(link);
                form.ShowDialog(this);
            }
        }
    }
}
