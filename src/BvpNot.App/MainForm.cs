using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using BvpNot.Core;
using Microsoft.Win32;

namespace BvpNot.App
{
    public sealed class MainForm : Form
    {
        private static readonly Color Ink = Color.FromArgb(32, 48, 68);
        private static readonly Color Muted = Color.FromArgb(90, 102, 116);
        private static readonly Color Accent = Color.FromArgb(34, 105, 170);
        private static readonly Color Warning = Color.FromArgb(196, 120, 20);
        private static readonly Color Danger = Color.FromArgb(178, 40, 40);
        private static readonly Color Ok = Color.FromArgb(28, 120, 66);

        private readonly IMergeService mergeService;
        private readonly TabControl tabs = new TabControl();
        private readonly TabPage bvpPage = new TabPage("БВП");
        private readonly TabPage notPage = new TabPage("НОТ");
        private readonly Dictionary<RegisterKind, TabPanel> panels = new Dictionary<RegisterKind, TabPanel>();
        private readonly FlowLayoutPanel stepsPanel = new FlowLayoutPanel();
        private readonly StepChip[] steps = new StepChip[3];
        private readonly Label titleLabel = new Label();
        private readonly Label subtitleLabel = new Label();
        private readonly Label versionLabel = new Label();
        private readonly Label statusLabel = new Label();
        private readonly ProgressBar progress = new ProgressBar();
        private readonly Button mergeButton = new Button();
        private readonly Button resolveButton = new Button();
        private readonly Button openWorkbookButton = new Button();
        private readonly Button openProtocolButton = new Button();
        private readonly Button openFolderButton = new Button();
        private readonly TextBox searchBox = new TextBox();
        private readonly DataGridView diagnostics = new DataGridView();
        private readonly System.Windows.Forms.Timer ticker = new System.Windows.Forms.Timer();
        private bool merging;

        public MainForm(IMergeService mergeService)
        {
            this.mergeService = mergeService ?? throw new ArgumentNullException(nameof(mergeService));
            Text = "БВП и НОТ — сведение реестров";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96F, 96F);
            MinimumSize = new Size(1000, 740);
            Size = new Size(1180, 860);
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.FromArgb(245, 247, 250);

            var menu = new MenuStrip();
            var about = new ToolStripMenuItem("О программе");
            about.Click += (s, e) => ShowAbout();
            menu.Items.Add(about);
            MainMenuStrip = menu;
            menu.TabIndex = 0;
            Controls.Add(menu);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(22, 12, 22, 16), ColumnCount = 1, RowCount = 4 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 88));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 46));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 46));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 54));
            layout.TabIndex = 1;
            Controls.Add(layout);
            layout.BringToFront();
            menu.BringToFront();

            BuildHeader(layout);
            BuildSteps(layout);

            tabs.Dock = DockStyle.Fill;
            tabs.TabIndex = 2;
            tabs.TabPages.Add(bvpPage);
            tabs.TabPages.Add(notPage);
            panels[RegisterKind.Bvp] = BuildTab(bvpPage, RegisterKind.Bvp);
            panels[RegisterKind.Not] = BuildTab(notPage, RegisterKind.Not);
            tabs.SelectedIndexChanged += (s, e) => RefreshResultPanel();
            layout.Controls.Add(tabs, 0, 2);

            BuildResultArea(layout);

            ticker.Interval = 80;
            ticker.Tick += (s, e) => { if (progress.Value < 90) progress.Value = Math.Min(90, progress.Value + 4); };

            foreach (var kind in new[] { RegisterKind.Bvp, RegisterKind.Not })
            {
                var panel = panels[kind];
                LoadSettings(kind, panel);
                panel.InputPath.TextChanged += (s, e) => { RefreshSteps(kind); };
                panel.PreviousPath.TextChanged += (s, e) => { RefreshSteps(kind); };
            }
            tabs.SelectedTab = bvpPage;
            RefreshAll(RegisterKind.Bvp);
            RefreshAll(RegisterKind.Not);
            RefreshResultPanel();
        }

        private void BuildHeader(TableLayoutPanel layout)
        {
            var header = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 200));
            header.TabIndex = 0;
            titleLabel.Text = "БВП и НОТ — сведение реестров";
            titleLabel.Font = new Font("Segoe UI", 20F, FontStyle.Bold);
            titleLabel.ForeColor = Ink;
            titleLabel.Dock = DockStyle.Fill;
            titleLabel.TextAlign = ContentAlignment.MiddleLeft;
            titleLabel.TabStop = false;
            subtitleLabel.Text = "Синтез реестров без вести пропавших и неопознанных трупов · свод, протокол, защита незавершённой недели";
            subtitleLabel.Font = new Font("Segoe UI", 9.5F);
            subtitleLabel.ForeColor = Muted;
            subtitleLabel.Dock = DockStyle.Top;
            subtitleLabel.TextAlign = ContentAlignment.MiddleLeft;
            subtitleLabel.TabStop = false;
            var titles = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 6, 0, 4) };
            titles.Controls.Add(titleLabel);
            titles.Controls.Add(subtitleLabel);
            titles.TabStop = false;
            versionLabel.Text = "BvpNot 1.0";
            versionLabel.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
            versionLabel.ForeColor = Color.White;
            versionLabel.Dock = DockStyle.Fill;
            versionLabel.TextAlign = ContentAlignment.MiddleRight;
            versionLabel.TabStop = false;
            var badge = new Panel { Dock = DockStyle.Fill, BackColor = Accent, Padding = new Padding(14, 0, 14, 0) };
            badge.Controls.Add(versionLabel);
            badge.TabStop = false;
            header.Controls.Add(titles, 0, 0);
            header.Controls.Add(badge, 1, 0);
            var band = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(232, 238, 246), Padding = new Padding(0, 8, 0, 10) };
            band.Controls.Add(header);
            band.TabStop = false;
            layout.Controls.Add(band, 0, 0);
        }

        private void BuildSteps(TableLayoutPanel layout)
        {
            var caption = new Label { Text = "Этапы:", Dock = DockStyle.Fill, ForeColor = Muted, TextAlign = ContentAlignment.MiddleLeft, TabStop = false };
            stepsPanel.Dock = DockStyle.Fill;
            stepsPanel.WrapContents = false;
            stepsPanel.TabIndex = 0;
            var titles = new[] { "Выбор файлов", "База свода", "Сведение" };
            for (var i = 0; i < steps.Length; i++)
            {
                steps[i] = new StepChip(i + 1, titles[i]);
                stepsPanel.Controls.Add(steps[i]);
            }
            var row = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 76));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.TabIndex = 0;
            row.Controls.Add(caption, 0, 0);
            row.Controls.Add(stepsPanel, 1, 0);
            layout.Controls.Add(row, 0, 1);
        }

        private TabPanel BuildTab(TabPage page, RegisterKind kind)
        {
            var panel = new TabPanel();
            page.BackColor = Color.White;
            page.Controls.Add(panel.Content);
            panel.Content.Dock = DockStyle.Fill;
            panel.Content.Padding = new Padding(18);
            panel.Content.ColumnCount = 3;
            panel.Content.RowCount = 6;
            panel.Content.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 122));
            panel.Content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            panel.Content.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 108));
            panel.Content.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            panel.Content.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            panel.Content.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            panel.Content.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            panel.Content.RowStyles.Add(new RowStyle(SizeType.Absolute, 96));
            panel.Content.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            panel.Content.TabIndex = 0;

            var title = new Label { Text = (kind == RegisterKind.Bvp ? "БВП" : "НОТ") + " — исходные файлы и параметры свода",
                Dock = DockStyle.Fill, ForeColor = Ink, Font = new Font("Segoe UI", 11F, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft, TabStop = false };
            panel.Content.Controls.Add(title, 0, 0);
            panel.Content.SetColumnSpan(title, 3);

            AddPathRow(panel, "Папка", panel.InputPath, "Обзор…", 0, kind == RegisterKind.Bvp ? "Выберите папку с исходными файлами БВП" : "Выберите папку с исходными файлами НОТ", 1);
            AddFileRow(panel, "Шаблон", panel.TemplatePath, "Выбрать…", 2, kind == RegisterKind.Bvp ? ".xlsx" : ".xls",
                "Выберите шаблон " + (kind == RegisterKind.Bvp ? "БВП" : "НОТ"));
            AddFileRow(panel, "Прошлый свод", panel.PreviousPath, "Выбрать…", 3, ".xls;*.xlsx", "Выберите предыдущий свод");
            panel.ClearBase.Text = "Очистить базу";
            panel.ClearBase.Dock = DockStyle.Fill;
            panel.ClearBase.Margin = new Padding(0, 3, 8, 3);
            panel.ClearBase.Click += (s, e) =>
            {
                panel.PreviousPath.Text = "";
                Remember(kind, "Previous", "");
                RefreshSteps(kind);
            };
            panel.Content.Controls.Add(panel.ClearBase, 0, 4);
            panel.SnapshotNote.Dock = DockStyle.Fill;
            panel.SnapshotNote.TextAlign = ContentAlignment.MiddleLeft;
            panel.SnapshotNote.TabStop = false;
            panel.SnapshotNote.ForeColor = Warning;
            panel.Content.Controls.Add(panel.SnapshotNote, 1, 4);
            panel.Content.SetColumnSpan(panel.SnapshotNote, 2);

            var cards = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, TabIndex = 5, Padding = new Padding(0, 2, 0, 2) };
            panel.CardFiles = new CounterCard("Файлы");
            panel.CardRows = new CounterCard("Строки в своде");
            panel.CardNotes = new CounterCard("Замечания");
            panel.CardBase = new CounterCard("База");
            cards.Controls.Add(panel.CardFiles);
            cards.Controls.Add(panel.CardRows);
            cards.Controls.Add(panel.CardNotes);
            cards.Controls.Add(panel.CardBase);
            panel.Content.Controls.Add(cards, 0, 5);
            panel.Content.SetColumnSpan(cards, 3);

            var hint = new Label
            {
                Text = "Шаблон задаёт внешний вид; прошлый свод — какие записи сохранить и обновить. Результаты сохраняются в папке «Результаты» рядом с исходной папкой. Своды программы не читаются как исходные данные.",
                Dock = DockStyle.Fill, ForeColor = Color.Gray, TextAlign = ContentAlignment.TopLeft, TabStop = false
            };
            panel.Content.Controls.Add(hint, 0, 6);
            panel.Content.SetColumnSpan(hint, 3);
            return panel;
        }

        private void AddPathRow(TabPanel panel, string labelText, TextBox box, string buttonText, int row, string title, int tabIndex)
        {
            panel.Content.Controls.Add(new Label { Text = labelText, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, TabStop = false }, 0, row);
            box.ReadOnly = true;
            box.Dock = DockStyle.Fill;
            box.Margin = new Padding(0, 4, 8, 4);
            box.TabIndex = tabIndex;
            panel.Content.Controls.Add(box, 1, row);
            var button = new Button { Text = buttonText, Dock = DockStyle.Fill, Margin = new Padding(0, 3, 0, 3), TabIndex = tabIndex + 1 };
            button.Click += (s, e) => ChooseFolder(box, title);
            panel.Content.Controls.Add(button, 2, row);
        }

        private void AddFileRow(TabPanel panel, string labelText, TextBox box, string buttonText, int row, string extension, string title)
        {
            panel.Content.Controls.Add(new Label { Text = labelText, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, TabStop = false }, 0, row);
            box.ReadOnly = true;
            box.Dock = DockStyle.Fill;
            box.Margin = new Padding(0, 4, 8, 4);
            panel.Content.Controls.Add(box, 1, row);
            var button = new Button { Text = buttonText, Dock = DockStyle.Fill, Margin = new Padding(0, 3, 0, 3) };
            button.Click += (s, e) => ChooseFile(box, title, extension);
            panel.Content.Controls.Add(button, 2, row);
        }

        private void BuildResultArea(TableLayoutPanel layout)
        {
            var result = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(0, 14, 0, 0) };
            result.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
            result.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            result.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            result.TabIndex = 3;
            layout.Controls.Add(result, 0, 3);

            var actions = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 210));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 470));
            actions.TabIndex = 0;
            statusLabel.Dock = DockStyle.Fill;
            statusLabel.Text = "Выберите папку с исходными файлами и запустите сведение.";
            statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            statusLabel.ForeColor = Ink;
            statusLabel.AutoEllipsis = false;
            statusLabel.TabIndex = 0;
            progress.Dock = DockStyle.Fill;
            progress.TabIndex = 1;
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, TabIndex = 2, Padding = new Padding(0, 2, 0, 2) };
            resolveButton.Text = "Незавершённый свод…";
            openWorkbookButton.Text = "Открыть свод";
            openProtocolButton.Text = "Открыть протокол";
            openFolderButton.Text = "Открыть результаты";
            mergeButton.Text = "Свести";
            foreach (var button in new[] { resolveButton, openWorkbookButton, openProtocolButton, openFolderButton })
            {
                button.Margin = new Padding(6, 4, 6, 4);
                button.FlatStyle = FlatStyle.Flat;
                button.FlatAppearance.BorderSize = 0;
                buttons.Controls.Add(button);
            }
            mergeButton.Margin = new Padding(6, 4, 6, 4);
            mergeButton.FlatStyle = FlatStyle.Flat;
            mergeButton.FlatAppearance.BorderSize = 0;
            mergeButton.BackColor = Accent;
            mergeButton.ForeColor = Color.White;
            mergeButton.Click += async (s, e) => await RunMergeAsync();
            buttons.Controls.Add(mergeButton);
            actions.Controls.Add(statusLabel, 0, 0);
            actions.Controls.Add(progress, 1, 0);
            actions.Controls.Add(buttons, 2, 0);
            result.Controls.Add(actions, 0, 0);

            var search = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
            search.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));
            search.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            search.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 240));
            search.TabIndex = 1;
            var searchCaption = new Label { Text = "Поиск:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, TabStop = false };
            searchBox.Dock = DockStyle.Fill;
            searchBox.AccessibleName = "Поиск по ФИО или номеру материала";
            searchBox.TabIndex = 2;
            searchBox.TextChanged += (s, e) => FillGrid();
            var searchHint = new Label { Text = "ФИО или номер материала", Dock = DockStyle.Fill, ForeColor = Muted,
                TextAlign = ContentAlignment.MiddleRight, TabStop = false };
            search.Controls.Add(searchCaption, 0, 0);
            search.Controls.Add(searchBox, 1, 0);
            search.Controls.Add(searchHint, 2, 0);
            result.Controls.Add(search, 0, 1);

            diagnostics.Dock = DockStyle.Fill;
            diagnostics.ReadOnly = true;
            diagnostics.AllowUserToAddRows = false;
            diagnostics.AllowUserToDeleteRows = false;
            diagnostics.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            diagnostics.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
            diagnostics.BackgroundColor = Color.White;
            diagnostics.RowHeadersVisible = false;
            diagnostics.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            diagnostics.MultiSelect = false;
            diagnostics.TabIndex = 3;
            diagnostics.Columns.Add("Person", "ФИО");
            diagnostics.Columns.Add("Material", "Материал");
            diagnostics.Columns.Add("Department", "Отдел");
            diagnostics.Columns.Add("Source", "Источник");
            diagnostics.Columns.Add("Correction", "Замечание");
            diagnostics.Columns[0].FillWeight = 90;
            diagnostics.Columns[1].FillWeight = 90;
            diagnostics.Columns[2].FillWeight = 80;
            diagnostics.Columns[3].FillWeight = 120;
            diagnostics.Columns[4].FillWeight = 230;
            diagnostics.Columns[3].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            diagnostics.Columns[4].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            diagnostics.CellMouseDoubleClick += (s, e) => ShowDiagnosticDetails();
            result.Controls.Add(diagnostics, 0, 2);

            // Кнопка «разрешить» — тот же прогон и тот же выбор, один раз в одном диалоге;
            // обработчик-дубликат убран, PreviousPath/Previous не трогается до полного результата.
            resolveButton.Click += (s, e) => RunMergeAsync();
            openWorkbookButton.Click += (s, e) => OpenFile(ActivePanel().LastWorkbook, "Не удалось открыть свод");
            openProtocolButton.Click += (s, e) => OpenFile(ActivePanel().LastProtocol, "Не удалось открыть протокол");
            openFolderButton.Click += (s, e) => OpenResultsFolder();
        }

        private void RefreshAll(RegisterKind kind)
        {
            RefreshSteps(kind);
            RefreshSnapshot(kind);
            var panel = panels[kind];
            panel.CardFiles.Set("—", Muted);
            panel.CardRows.Set("—", Muted);
            panel.CardNotes.Set("—", Muted);
            panel.CardBase.Set(panel.PreviousPath.Text == "" ? "не задана" : Path.GetFileName(panel.PreviousPath.Text),
                panel.PreviousPath.Text == "" ? Muted : Ok);
        }

        private void RefreshSteps(RegisterKind kind)
        {
            var panel = panels[kind];
            var fileStep = panel.InputPath.Text != "" && Directory.Exists(panel.InputPath.Text) ? "done" : "active";
            var baseStep = panel.PreviousPath.Text != "" ? "done" : "active";
            var mergeStep = panel.LastComplete ? "done" : "ready";
            SetStep(0, fileStep);
            SetStep(1, baseStep);
            SetStep(2, mergeStep);
        }

        private void SetStep(int index, string state)
        {
            steps[index].SetState(state);
        }

        private void RefreshSnapshot(RegisterKind kind)
        {
            var panel = panels[kind];
            var output = OutputFolder(kind);
            // Проблема незавершённого свода переживает смену входной папки: главное — запомненный
            // путь к своду, а не поиск только в текущей новой папке результатов.
            var remembered = RememberedSnapshot(kind);
            var scanned = GeneratedWorkbook.FindLatestUnfinished(output, kind);
            var pending = !string.IsNullOrWhiteSpace(remembered) && File.Exists(remembered) ? remembered : scanned;
            panel.PendingSnapshot = pending;
            var resolved = ResolvedSnapshot(kind);
            var blocked = pending != null && !string.Equals(pending, resolved, StringComparison.OrdinalIgnoreCase);
            if (pending == null)
            {
                panel.SnapshotNote.Text = "";
                panel.SnapshotNote.ForeColor = Warning;
            }
            else if (blocked)
            {
                panel.SnapshotNote.Text = "Незавершённый свод: " + Path.GetFileName(pending) +
                    " — найденные записи сохранены, переход к новой неделе заблокирован до разрешения.";
                panel.SnapshotNote.ForeColor = Danger;
            }
            else
            {
                panel.SnapshotNote.Text = "Незавершённый свод: " + Path.GetFileName(pending) + " — разрешён, файл сохранён.";
                panel.SnapshotNote.ForeColor = Warning;
            }
            resolveButton.Enabled = blocked && !merging;
            panel.CardBase.Set(panel.PreviousPath.Text == ""
                    ? (pending != null ? "незавершённый свод" : "не задана")
                    : Path.GetFileName(panel.PreviousPath.Text),
                panel.PreviousPath.Text != "" ? Ok : (pending != null ? Danger : Muted));
        }

        private async Task RunMergeAsync()
        {
            if (merging) return;
            var kind = ActiveKind();
            var panel = ActivePanel();
            if (!Directory.Exists(panel.InputPath.Text))
            {
                MessageBox.Show(this, "Выбранная папка не существует. Проверьте путь или выберите другую папку.", "Папка не найдена",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var output = OutputFolder(kind);
            RefreshSnapshot(kind);
            var blockedSnapshot = panel.PendingSnapshot;
            string snapshotAction = null;
            if (blockedSnapshot != null &&
                !string.Equals(blockedSnapshot, ResolvedSnapshot(kind), StringComparison.OrdinalIgnoreCase))
            {
                snapshotAction = PromptSnapshotAction(kind, panel);
                if (snapshotAction == null)
                {
                    SetStatus("Переход к новой неделе заблокирован: разрешите незавершённый свод.");
                    return;
                }
            }

            merging = true;
            var failed = false;
            SetControlsEnabled(false);
            SetStatus("Подготовка к сведению…");
            progress.Style = ProgressBarStyle.Blocks;
            progress.Value = 0;
            ticker.Start();
            try
            {
                var template = panel.TemplatePath.Text;
                if (string.IsNullOrWhiteSpace(template))
                {
                    var defaultName = kind == RegisterKind.Bvp ? "БВП.xlsx" : "НОТ.xls";
                    template = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Шаблоны", defaultName);
                }
                if (!File.Exists(template))
                {
                    MessageBox.Show(this, "Шаблон не найден: " + template + ". Выберите файл шаблона или поместите его в папку «Шаблоны» рядом с программой.",
                        "Нет шаблона", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                panel.TemplatePath.Text = template;
                Remember(kind, "Input", panel.InputPath.Text);
                Remember(kind, "Template", template);
                var previous = string.IsNullOrWhiteSpace(panel.PreviousPath.Text) ? null : panel.PreviousPath.Text;
                if (snapshotAction == "continue") previous = blockedSnapshot;
                var result = await Task.Run(() => MergeWithOptions(kind, panel.InputPath.Text, output, template, previous, SetStatus));
                if (result == null) throw new InvalidOperationException("Служба сведения вернула пустой результат.");
                panel.LastResult = result;
                panel.LastWorkbook = result.WorkbookPath;
                panel.LastProtocol = result.ProtocolPath;
                panel.LastDiagnostics = result.Diagnostics.ToList();
                panel.LastComplete = result.IsComplete;
                panel.LastStatus = result.IsComplete
                    ? string.Format("Сведение завершено. Файлов: {0}/{1}; строк в своде: {2}. Замечаний: {3}.",
                        result.FilesRead, result.FilesFound, result.OutputRows, result.Diagnostics.Count)
                    : string.Format("НЕПОЛНЫЙ РЕЗУЛЬТАТ — сведение не завершено полностью. Файлов: {0}/{1}; строк в своде: {2}. Замечаний: {3}. Незавершённый свод сохранён.",
                        result.FilesRead, result.FilesFound, result.OutputRows, result.Diagnostics.Count);
                panel.CardFiles.Set(result.FilesRead + " / " + result.FilesFound, result.IsComplete ? Ok : Warning);
                panel.CardRows.Set(result.OutputRows.ToString(), Ink);
                panel.CardNotes.Set(result.Diagnostics.Count.ToString(), result.Diagnostics.Count == 0 ? Ok : Warning);
                if (result.IsComplete && !string.IsNullOrWhiteSpace(result.WorkbookPath))
                {
                    panel.PreviousPath.Text = result.WorkbookPath;
                    Remember(kind, "Previous", panel.PreviousPath.Text);
                    if (blockedSnapshot != null) Remember(kind, "ResolvedSnapshot", blockedSnapshot);
                }
                // Незавершённый свод обновляется только при реальном его результате. При неполном
                // результате без книги (например, все входы пропущены) прежний незавершённый свод
                // может остаться: память о нём и о его входной папке не стираем, пока он не разрешён.
                if (result.SnapshotPath != null)
                {
                    Remember(kind, "Snapshot", result.SnapshotPath);
                    Remember(kind, "SnapshotInput", panel.InputPath.Text);
                }
                else if (result.IsComplete && !string.IsNullOrWhiteSpace(result.WorkbookPath))
                {
                    Remember(kind, "Snapshot", "");
                    Remember(kind, "SnapshotInput", "");
                }
                RefreshSnapshot(kind);
                RefreshSteps(kind);
                FillGrid();
            }
            catch (Exception ex)
            {
                failed = true;
                panel.LastStatus = "Ошибка при сведении. Результат не подтверждён как полный.";
                SetStatus(panel.LastStatus);
                MessageBox.Show(this, ex.Message, "Ошибка сведения", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                ticker.Stop();
                if (!failed) progress.Value = 100;
                merging = false;
                SetControlsEnabled(true);
                RefreshResultPanel();
            }
        }

        private MergeResult MergeWithOptions(RegisterKind kind, string input, string output, string template, string previous, Action<string> progress)
        {
            if (!(mergeService is ITemplateMergeService templateService))
                throw new InvalidOperationException("Служба сведения не поддерживает шаблон и прошлый свод.");
            return templateService.Merge(kind, input, output, template, previous, progress);
        }

        private void RefreshResultPanel()
        {
            var kind = ActiveKind();
            var panel = panels[kind];
            if (panel.LastStatus != null) statusLabel.Text = panel.LastStatus;
            openWorkbookButton.Enabled = !string.IsNullOrWhiteSpace(panel.LastWorkbook) && File.Exists(panel.LastWorkbook);
            openProtocolButton.Enabled = !string.IsNullOrWhiteSpace(panel.LastProtocol) && File.Exists(panel.LastProtocol);
            openFolderButton.Enabled = Directory.Exists(OutputFolder(kind));
            FillGrid();
        }

        private void FillGrid()
        {
            var panel = ActivePanel();
            var query = searchBox.Text.Trim();
            diagnostics.Rows.Clear();
            if (panel.LastDiagnostics == null) return;
            foreach (var item in panel.LastDiagnostics)
            {
                if (query != "" && !Contains(item.Person, query) && !Contains(item.Material, query)) continue;
                var source = item.File ?? "";
                if (!string.IsNullOrWhiteSpace(item.Sheet)) source += " · " + item.Sheet;
                if (item.Row.HasValue) source += " · строка " + item.Row.Value;
                if (!string.IsNullOrWhiteSpace(item.Cell)) source += " · " + item.Cell;
                diagnostics.Rows.Add(item.Person ?? "", item.Material ?? "", item.Department ?? "", source, item.Message ?? "");
            }
        }

        private static bool Contains(string value, string query) =>
            value != null && value.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;

        private void ShowDiagnosticDetails()
        {
            var row = diagnostics.CurrentRow;
            if (row == null) return;
            var text = string.Format("ФИО: {0}\r\nМатериал: {1}\r\nОтдел: {2}\r\nИсточник: {3}\r\nЗамечание: {4}",
                row.Cells[0].Value, row.Cells[1].Value, row.Cells[2].Value, row.Cells[3].Value, row.Cells[4].Value);
            using (var form = new Form { Text = "Замечание — полный текст", FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false,
                ClientSize = new Size(620, 300), Font = Font })
            {
                var box = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill,
                    WordWrap = false, Padding = new Padding(12), TabIndex = 0 };
                box.Text = text;
                form.Controls.Add(box);
                form.ShowDialog(this);
            }
        }

        private RegisterKind ActiveKind() => tabs.SelectedTab == bvpPage ? RegisterKind.Bvp : RegisterKind.Not;

        private TabPanel ActivePanel() => panels[ActiveKind()];

        private string OutputFolder(RegisterKind kind)
        {
            var input = panels[kind].InputPath.Text;
            if (string.IsNullOrWhiteSpace(input)) return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Результаты");
            var parent = Directory.GetParent(input);
            return Path.Combine(parent == null ? input : parent.FullName, "Результаты");
        }

        private static void ChooseFolder(TextBox target, string title)
        {
            var selected = FolderPicker.Pick(null, target.Text, title);
            if (!string.IsNullOrWhiteSpace(selected)) target.Text = selected;
        }

        private static void ChooseFile(TextBox target, string title, string extension)
        {
            using (var dialog = new OpenFileDialog { Title = title, Filter = "Excel (*" + extension + ")|*" + extension + "|Все файлы (*.*)|*.*", CheckFileExists = true })
                if (dialog.ShowDialog() == DialogResult.OK) target.Text = dialog.FileName;
        }

        // Два понятных безопасных действия. Отмена ничего не подтверждает.
        // Повтор с подтверждённой базой разрешён только при непустом известном пути базы,
        // реально сохранённой подтверждённой книге и полном нормализованном совпадении
        // входной папки незавершённого свода с текущей — иначе этот вариант пропустил бы строки.
        private string PromptSnapshotAction(RegisterKind kind, TabPanel panel)
        {
            var snapshot = panel.PendingSnapshot;
            var previous = panel.PreviousPath.Text;
            var previousValid = previous != "" && File.Exists(previous);
            var snapshotInput = RememberedSnapshotInput(kind);
            var inputsMatch = !string.IsNullOrWhiteSpace(snapshotInput) && NormalizedPathsEqual(snapshotInput, panel.InputPath.Text);
            var repeatAllowed = previousValid && inputsMatch;
            var explanation = repeatAllowed
                ? "Доступны два безопасных действия:\r\n" +
                  "• Повторить неделю с подтверждённой базой — сведение по текущему входу с уже подтверждённой базой. Строки незавершённого свода в этом прогоне не войдут; статус разрешается только после полного результата.\r\n" +
                  "• Продолжить со строками незавершённого свода — незавершённый свод послужит базой только для этого прогона. Прежняя база не меняется до полного результата."
                : "Доступно одно безопасное действие:\r\n" +
                  "Продолжить со строками незавершённого свода — незавершённый свод послужит базой только для этого прогона. Прежняя база не меняется до полного результата.\r\n\r\n" +
                  "Вариант «Повторить неделю с подтверждённой базой» не предложен: не найдена реально сохранённая подтверждённая база или входная папка отличается — этот вариант пропустил бы строки незавершённого свода.";
            string choice = null;
            using (var form = new Form { Text = "Незавершённый свод", FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false,
                MinimumSize = new Size(560, 340), ClientSize = new Size(720, 460), Font = Font })
            {
                var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(14) };
                var body = new Label
                {
                    Dock = DockStyle.Top,
                    Text = "Незавершённый свод:\r\n" + snapshot + "\r\n\r\nНайденные записи сохранены, но база не подтверждена. " + explanation,
                    Padding = new Padding(0, 0, 0, 12), TextAlign = ContentAlignment.TopLeft, TabStop = false
                };
                scroll.Controls.Add(body);
                // Вертикальная раскладка кнопок: по одной строке на действие, ширина под текст.
                var buttons = new TableLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    ColumnCount = 1,
                    Padding = new Padding(14, 8, 14, 12),
                    AutoSize = false
                };
                buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                var rows = repeatAllowed ? 2 : 1;
                buttons.RowCount = rows;
                for (var i = 0; i < rows; i++)
                    buttons.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));
                Button cancel = null;
                if (repeatAllowed)
                {
                    var repeat = new Button { Text = "Повторить неделю с подтверждённой базой", Dock = DockStyle.Fill, Height = 40 };
                    repeat.Click += (s, e) => { choice = "repeat"; form.DialogResult = DialogResult.OK; };
                    buttons.Controls.Add(repeat, 0, 0);
                }
                var cont = new Button { Text = "Продолжить со строками незавершённого свода", Dock = DockStyle.Fill, Height = 40 };
                cont.Click += (s, e) => { choice = "continue"; form.DialogResult = DialogResult.OK; };
                buttons.Controls.Add(cont, 0, repeatAllowed ? 1 : 0);
                cancel = new Button { Text = "Отмена", Dock = DockStyle.Fill, Height = 40, DialogResult = DialogResult.Cancel };
                buttons.Controls.Add(cancel, 0, rows);
                buttons.RowStyles.Add(new RowStyle(SizeType.Absolute, 12F));
                cancel.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
                form.AcceptButton = cancel;
                form.CancelButton = cancel;
                form.Controls.Add(scroll);
                form.Controls.Add(buttons);
                form.ShowDialog(this);
            }
            return choice;
        }

        // Полное сравнение путей: нормализация и обфускация регистра (Windows).
        private static bool NormalizedPathsEqual(string left, string right)
        {
            if (string.Equals(left, right, StringComparison.OrdinalIgnoreCase)) return true;
            try
            {
                return string.Equals(Path.GetFullPath(left), Path.GetFullPath(right), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception)
            {
                return false;
            }
        }

        private string RememberedSnapshotInput(RegisterKind kind) => RegistryValue(kind, "SnapshotInput");

        private void OpenFile(string path, string errorTitle)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return;
            try { System.Diagnostics.Process.Start(path); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, errorTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        private void OpenResultsFolder()
        {
            try
            {
                var output = OutputFolder(ActiveKind());
                if (Directory.Exists(output)) System.Diagnostics.Process.Start("explorer.exe", output);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Не удалось открыть папку результатов", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SetControlsEnabled(bool enabled)
        {
            mergeButton.Enabled = enabled;
            resolveButton.Enabled = enabled && panels[ActiveKind()].PendingSnapshot != null &&
                !string.Equals(panels[ActiveKind()].PendingSnapshot, ResolvedSnapshot(ActiveKind()), StringComparison.OrdinalIgnoreCase);
            openWorkbookButton.Enabled = enabled;
            openProtocolButton.Enabled = enabled;
            openFolderButton.Enabled = enabled;
        }

        private void SetStatus(string text)
        {
            if (InvokeRequired) { BeginInvoke(new Action<string>(SetStatus), text); return; }
            statusLabel.Text = text;
        }

        private void LoadSettings(RegisterKind kind, TabPanel panel)
        {
            var key = kind == RegisterKind.Bvp ? "БВП" : "НОТ";
            panel.InputPath.Text = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, key);
            using (var saved = Registry.CurrentUser.OpenSubKey(@"Software\BvpNot\" + key))
            {
                var folder = saved?.GetValue("Input") as string;
                if (Directory.Exists(folder)) panel.InputPath.Text = folder;
                var template = saved?.GetValue("Template") as string;
                if (File.Exists(template)) panel.TemplatePath.Text = template;
                var previous = saved?.GetValue("Previous") as string;
                if (File.Exists(previous)) panel.PreviousPath.Text = previous;
            }
        }

        private string ResolvedSnapshot(RegisterKind kind) => RegistryValue(kind, "ResolvedSnapshot");

        private string RememberedSnapshot(RegisterKind kind) => RegistryValue(kind, "Snapshot");

        private static string RegistryValue(RegisterKind kind, string name)
        {
            try
            {
                using (var saved = Registry.CurrentUser.OpenSubKey(@"Software\BvpNot\" + (kind == RegisterKind.Bvp ? "БВП" : "НОТ")))
                    return saved?.GetValue(name) as string ?? "";
            }
            catch (UnauthorizedAccessException) { return ""; }
            catch (System.Security.SecurityException) { return ""; }
        }

        private static void Remember(RegisterKind kind, string name, string value)
        {
            var key = kind == RegisterKind.Bvp ? "БВП" : "НОТ";
            try
            {
                using (var saved = Registry.CurrentUser.CreateSubKey(@"Software\BvpNot\" + key))
                    saved?.SetValue(name, value);
            }
            catch (UnauthorizedAccessException) { }
            catch (System.Security.SecurityException) { }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (merging)
            {
                e.Cancel = true;
                MessageBox.Show(this, "Дождитесь завершения сведения и сохранения результатов.", "Сведение выполняется",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            base.OnFormClosing(e);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            ticker.Dispose();
            base.OnFormClosed(e);
        }

        private void ShowAbout()
        {
            using (var form = new Form { Text = "О программе", FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false, ClientSize = new Size(520, 160), Font = Font })
            {
                var text = new Label { AutoSize = false, Dock = DockStyle.Top, Height = 100, Padding = new Padding(14),
                    Text = "БВП и НОТ — сведение реестров, синтез сводов и протоколов, защита записей незавершённой недели.\r\nРазработчик — старший следователь-криминалист отдела криминалистики СУ СК России по Ростовской области майор юстиции Гайнутдинов С.И. По вопросам обращаться в мессенджер MAX" };
                var link = new LinkLabel { Text = "Открыть MAX", AutoSize = true, Left = 14, Top = 114 };
                link.Links.Add(0, link.Text.Length, "https://max.ru/u/f9LHodD0cOLb-C2J5nHQRwUNHoiGdkwYDISsh_pfoGt6_UnKDzJzkrKoLg0");
                link.LinkClicked += (s, e) => System.Diagnostics.Process.Start(e.Link.LinkData.ToString());
                form.Controls.Add(text);
                form.Controls.Add(link);
                form.ShowDialog(this);
            }
        }

        private sealed class TabPanel
        {
            public TableLayoutPanel Content = new TableLayoutPanel();
            public TextBox InputPath = new TextBox();
            public TextBox TemplatePath = new TextBox();
            public TextBox PreviousPath = new TextBox();
            public Button ClearBase = new Button { Text = "Очистить базу" };
            public Label SnapshotNote = new Label();
            public CounterCard CardFiles;
            public CounterCard CardRows;
            public CounterCard CardNotes;
            public CounterCard CardBase;
            public string LastWorkbook;
            public string LastProtocol;
            public string LastStatus;
            public string PendingSnapshot;
            public bool LastComplete;
            public List<Diagnostic> LastDiagnostics = new List<Diagnostic>();
            public MergeResult LastResult;
        }

        private sealed class CounterCard : Panel
        {
            private readonly Label title;
            private readonly Label value;

            public CounterCard(string titleText)
            {
                Width = 215;
                Height = 72;
                BackColor = Color.FromArgb(240, 244, 250);
                Padding = new Padding(12, 8, 12, 8);
                title = new Label { Text = titleText, Dock = DockStyle.Top, ForeColor = Muted, TabStop = false };
                value = new Label { Dock = DockStyle.Fill, ForeColor = Ink, Font = new Font("Segoe UI", 13F, FontStyle.Bold), TabStop = false };
                Controls.Add(title);
                Controls.Add(value);
            }

            public void Set(string text, Color tone)
            {
                value.Text = text ?? "—";
                value.ForeColor = tone;
            }
        }

        private sealed class StepChip : Panel
        {
            private readonly Label number;
            private readonly Label text;
            private readonly string baseText;

            public StepChip(int numberValue, string textValue)
            {
                baseText = textValue;
                Width = 230;
                Height = 34;
                Margin = new Padding(10, 2, 0, 2);
                Padding = new Padding(10, 0, 10, 0);
                BackColor = Color.FromArgb(226, 232, 240);
                number = new Label { Text = numberValue.ToString(), Dock = DockStyle.Left, Width = 24, ForeColor = Muted,
                    TextAlign = ContentAlignment.MiddleCenter, TabStop = false, Font = new Font("Segoe UI", 9F, FontStyle.Bold) };
                text = new Label { Text = textValue, Dock = DockStyle.Fill, ForeColor = Ink, TextAlign = ContentAlignment.MiddleLeft, TabStop = false };
                Controls.Add(number);
                Controls.Add(text);
            }

            public void SetState(string state)
            {
                switch (state)
                {
                    case "done":
                        BackColor = Color.FromArgb(224, 240, 232);
                        number.ForeColor = Ok;
                        text.ForeColor = Ok;
                        text.Text = baseText + " ✓";
                        break;
                    case "active":
                        BackColor = Color.FromArgb(255, 244, 224);
                        number.ForeColor = Warning;
                        text.ForeColor = Ink;
                        break;
                    case "ready":
                        BackColor = Color.FromArgb(226, 232, 240);
                        number.ForeColor = Muted;
                        text.ForeColor = Ink;
                        break;
                    default:
                        break;
                }
            }
        }
    }
}
