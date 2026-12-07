using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

sealed class RenameWindow : Form
{
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    static extern int StrCmpLogicalW(string a, string b);
    static readonly StringComparer PathComparer = StringComparer.OrdinalIgnoreCase;

    static readonly Dictionary<string, string[]> Strings = new Dictionary<string, string[]>
    {
        { "Title", new[] { "Subtitle Batch Renamer", "자막 파일명 일괄 변경", "字幕ファイル一括リネーム", "Renombrador de subtítulos", "字幕文件批量重命名" } },
        { "ToRight", new[] { "Copy left names to right", "왼쪽 이름을 오른쪽에 적용", "左の名前を右に適用", "Copiar nombres de izquierda a derecha", "将左侧名称应用到右侧" } },
        { "ToLeft", new[] { "Copy right names to left", "오른쪽 이름을 왼쪽에 적용", "右の名前を左に適用", "Copiar nombres de derecha a izquierda", "将右侧名称应用到左侧" } },
        { "Apply", new[] { "Rename files", "파일명 일괄 변경", "一括リネーム", "Renombrar archivos", "批量重命名" } },
        { "Left", new[] { "Left files · Drop files here", "왼쪽 파일 · 파일을 여기에 끌어놓으세요", "左側 · ファイルをドロップ", "Izquierda · Suelta los archivos aquí", "左侧 · 将文件拖到这里" } },
        { "Right", new[] { "Right files · Drop files here", "오른쪽 파일 · 파일을 여기에 끌어놓으세요", "右側 · ファイルをドロップ", "Derecha · Suelta los archivos aquí", "右侧 · 将文件拖到这里" } },
        { "Add", new[] { "Add files", "파일 추가", "ファイルを追加", "Añadir archivos", "添加文件" } },
        { "Sort", new[] { "Sort by name", "이름순", "名前順", "Ordenar por nombre", "按名称排序" } },
        { "Remove", new[] { "Remove from list", "목록에서 빼기", "一覧から除外", "Quitar de la lista", "从列表移除" } },
        { "Row", new[] { "#", "줄", "行", "Fila", "行" } },
        { "Current", new[] { "Current name", "현재 파일명", "現在の名前", "Nombre actual", "当前文件名" } },
        { "New", new[] { "New name", "변경 후 파일명", "変更後の名前", "Nombre nuevo", "新文件名" } },
        { "All", new[] { "All files", "모든 파일", "すべてのファイル", "Todos los archivos", "所有文件" } },
        { "Empty", new[] { "Add files to both sides. Files on the same row are paired.", "양쪽에 파일을 추가하세요. 같은 줄끼리 짝을 맞춥니다.", "両側にファイルを追加してください。同じ行がペアになります。", "Añade archivos a ambos lados. Se emparejan por fila.", "请向两侧添加文件。同一行的文件将配对。" } },
        { "Unequal", new[] { "Both sides must have the same number of files.", "양쪽 파일 수를 맞춰주세요.", "両側のファイル数を揃えてください。", "Ambos lados deben tener la misma cantidad de archivos.", "两侧的文件数量必须相同。" } },
        { "Same", new[] { "The filenames already match.", "이미 모든 파일명이 일치합니다.", "ファイル名はすでに一致しています。", "Los nombres ya coinciden.", "文件名已匹配。" } },
        { "Pending", new[] { "{0} file(s) ready to rename. Check the pairs row by row.", "{0}개 변경 예정 · 같은 줄끼리 짝을 맞춥니다.", "{0} 件を変更予定。同じ行の組み合わせを確認してください。", "{0} archivo(s) por renombrar. Revisa cada fila.", "将重命名 {0} 个文件。请逐行核对。" } },
        { "Missing", new[] { "File not found. {0}", "대상 파일을 찾을 수 없습니다. {0}", "ファイルが見つかりません。{0}", "No se encuentra el archivo. {0}", "找不到文件。{0}" } },
        { "Duplicate", new[] { "Duplicate output name. {0}", "변경 후 이름이 중복됩니다. {0}", "変更後の名前が重複しています。{0}", "El nombre nuevo está duplicado. {0}", "新文件名重复。{0}" } },
        { "Shared", new[] { "This file is on both sides. {0}", "양쪽 목록에 같은 파일이 있습니다. {0}", "同じファイルが両側にあります。{0}", "Este archivo aparece en ambos lados. {0}", "两侧列表包含同一文件。{0}" } },
        { "Exists", new[] { "A file or folder already has this name. {0}", "같은 이름의 파일 또는 폴더가 있습니다. {0}", "同じ名前のファイルまたはフォルダーがあります。{0}", "Ya existe un archivo o carpeta con ese nombre. {0}", "已存在同名文件或文件夹。{0}" } },
        { "Restored", new[] { "Any changes were rolled back.", "변경된 파일은 원래 이름으로 복구했습니다.", "変更を元に戻しました。", "Se revirtieron los cambios.", "已恢复原文件名。" } },
        { "Recovery", new[] { "Files that could not be restored automatically", "자동 복구가 끝나지 않은 파일", "自動復元できなかったファイル", "Archivos que no se pudieron restaurar automáticamente", "无法自动恢复的文件" } },
        { "Confirm", new[] { "Rename {0} file(s)?", "{0}개 파일의 이름을 변경할까요?", "{0} 件のファイル名を変更しますか？", "¿Renombrar {0} archivo(s)?", "要重命名 {0} 个文件吗？" } },
        { "Done", new[] { "Renamed {0} file(s).", "{0}개 파일명 변경 완료", "{0} 件の名前を変更しました。", "Se renombraron {0} archivo(s).", "已重命名 {0} 个文件。" } },
        { "Failed", new[] { "Rename failed", "변경 실패", "名前の変更に失敗しました", "Error al renombrar", "重命名失败" } },
    };
    static int language;
    static string T(string key, params object[] args)
    {
        return string.Format(Strings[key][language], args);
    }

    void Translate(Control parent)
    {
        foreach (Control control in parent.Controls)
        {
            var key = control.Tag as string;
            if (key != null) control.Text = T(key);
            Translate(control);
        }
    }

    void SetLanguage(int index)
    {
        language = index;
        Text = T("Title");
        Translate(this);
        foreach (var side in new[] { left, right })
        {
            side.View.Columns[0].Text = T("Row");
            side.View.Columns[1].Text = T("Current");
            side.View.Columns[2].Text = T("New");
        }
        RefreshPlan();
    }

    sealed class Side
    {
        public readonly List<string> Paths = new List<string>();
        public readonly ListView View = new ListView();
    }

    sealed class Change
    {
        public string From, To, Temp;
    }

    readonly Side left = new Side(), right = new Side();
    readonly RadioButton toRight = new RadioButton(), toLeft = new RadioButton();
    readonly Label status = new Label();
    readonly Button apply = new Button();
    List<Change> plan = new List<Change>();

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length == 1 && args[0] == "--self-test") return SelfTest();
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new RenameWindow());
        return 0;
    }

    RenameWindow()
    {
        Text = T("Title");
        StartPosition = FormStartPosition.CenterScreen;
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        ClientSize = new Size(1060, 620);
        MinimumSize = new Size(790, 450);
        Font = new Font("맑은 고딕", 10);
        AutoScaleMode = AutoScaleMode.Font;
        BackColor = Color.FromArgb(242, 246, 250);

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), RowCount = 4, ColumnCount = 2 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(layout);

        var title = new Label { Tag = "Title", Text = T("Title"), AutoSize = true, Font = new Font(Font.FontFamily, 19, FontStyle.Bold), Margin = new Padding(3, 0, 3, 6) };
        layout.Controls.Add(title, 0, 0);
        layout.SetColumnSpan(title, 2);

        var directions = Toolbar();
        toRight.Tag = "ToRight";
        toLeft.Tag = "ToLeft";
        toRight.AutoSize = toLeft.AutoSize = true;
        toRight.Checked = true;
        toRight.CheckedChanged += delegate { RefreshPlan(); };
        var languages = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 130, AccessibleName = "Language" };
        languages.Items.AddRange(new object[] { "English", "한국어", "日本語", "Español", "简体中文" });
        languages.SelectedIndex = 0;
        languages.SelectedIndexChanged += delegate { SetLanguage(languages.SelectedIndex); };
        directions.Controls.Add(languages);
        directions.Controls.Add(toRight);
        directions.Controls.Add(toLeft);
        layout.Controls.Add(directions, 0, 1);
        layout.SetColumnSpan(directions, 2);

        layout.Controls.Add(BuildSide(left, "Left"), 0, 2);
        layout.Controls.Add(BuildSide(right, "Right"), 1, 2);

        var footer = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2 };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        status.Dock = DockStyle.Fill;
        status.MinimumSize = new Size(0, 46);
        status.TextAlign = ContentAlignment.MiddleLeft;
        apply.Tag = "Apply";
        apply.AutoSize = true;
        apply.Padding = new Padding(10, 6, 10, 6);
        apply.BackColor = Color.FromArgb(26, 82, 155);
        apply.ForeColor = Color.White;
        apply.FlatStyle = FlatStyle.Flat;
        apply.Click += delegate { ApplyChanges(); };
        footer.Controls.Add(status, 0, 0);
        footer.Controls.Add(apply, 1, 0);
        layout.Controls.Add(footer, 0, 3);
        layout.SetColumnSpan(footer, 2);
        SetLanguage(0);
    }

    static FlowLayoutPanel Toolbar()
    {
        return new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true };
    }

    Control BuildSide(Side side, string title)
    {
        var panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        panel.Controls.Add(new Label { Tag = title, AutoSize = true }, 0, 0);

        var bar = Toolbar();
        AddButton(bar, "Add", delegate {
            using (var picker = new OpenFileDialog { Multiselect = true, Filter = T("All") + "|*.*" })
                if (picker.ShowDialog(this) == DialogResult.OK) AddFiles(side, picker.FileNames);
        });
        AddButton(bar, "Sort", delegate { Sort(side); RefreshPlan(); });
        AddButton(bar, "↑", delegate { Reorder(side, -1); });
        AddButton(bar, "↓", delegate { Reorder(side, 1); });
        AddButton(bar, "Remove", delegate {
            foreach (int index in side.View.SelectedIndices.Cast<int>().Reverse()) side.Paths.RemoveAt(index);
            RefreshPlan();
        });
        panel.Controls.Add(bar, 0, 1);

        var view = side.View;
        view.Dock = DockStyle.Fill;
        view.View = View.Details;
        view.FullRowSelect = true;
        view.ShowItemToolTips = true;
        view.HideSelection = false;
        view.AllowDrop = true;
        view.Columns.Add(T("Row"), 45);
        view.Columns.Add(T("Current"), 210);
        view.Columns.Add(T("New"), 210);
        view.DragEnter += delegate(object sender, DragEventArgs e) {
            e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        };
        view.DragDrop += delegate(object sender, DragEventArgs e) {
            var files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files != null) AddFiles(side, files);
        };
        panel.Controls.Add(view, 0, 2);
        return panel;
    }

    static void AddButton(Control bar, string label, Action action)
    {
        var button = new Button { Text = label, Tag = Strings.ContainsKey(label) ? label : null, AutoSize = true };
        button.Click += delegate { action(); };
        bar.Controls.Add(button);
    }

    void AddFiles(Side side, IEnumerable<string> paths)
    {
        var known = new HashSet<string>(side.Paths, PathComparer);
        side.Paths.AddRange(paths.Where(path => File.Exists(path) && known.Add(path)));
        Sort(side);
        RefreshPlan();
    }

    static void Sort(Side side)
    {
        side.Paths.Sort(delegate(string a, string b) {
            int order = StrCmpLogicalW(Path.GetFileName(a), Path.GetFileName(b));
            return order == 0 ? PathComparer.Compare(a, b) : order;
        });
    }

    void Reorder(Side side, int step)
    {
        if (side.View.SelectedIndices.Count != 1) return;
        int from = side.View.SelectedIndices[0], to = from + step;
        if (to < 0 || to >= side.Paths.Count) return;
        string path = side.Paths[from];
        side.Paths.RemoveAt(from);
        side.Paths.Insert(to, path);
        RefreshPlan();
        side.View.Items[to].Selected = true;
        side.View.Items[to].Focused = true;
        side.View.EnsureVisible(to);
    }

    static List<Change> MakePlan(List<string> source, List<string> target)
    {
        var result = new List<Change>();
        for (int i = 0; i < Math.Min(source.Count, target.Count); i++)
        {
            string name = Path.GetFileNameWithoutExtension(source[i]) + Path.GetExtension(target[i]);
            result.Add(new Change { From = target[i], To = Path.Combine(Path.GetDirectoryName(target[i]), name) });
        }
        return result;
    }

    void RefreshPlan()
    {
        var source = toRight.Checked ? left : right;
        var target = toRight.Checked ? right : left;
        var pairs = MakePlan(source.Paths, target.Paths);
        plan = pairs.Where(c => !string.Equals(c.From, c.To, StringComparison.Ordinal)).ToList();
        DrawRows(source, null);
        DrawRows(target, pairs);

        string problem = null;
        if (source.Paths.Count == 0 || target.Paths.Count == 0)
            problem = T("Empty");
        else if (source.Paths.Count != target.Paths.Count)
            problem = T("Unequal");
        else if (plan.Count == 0)
            problem = T("Same");
        else
            problem = Validate(pairs, plan, source.Paths);
        apply.Enabled = problem == null;
        status.Text = problem ?? T("Pending", plan.Count);
    }

    static void DrawRows(Side side, List<Change> pairs)
    {
        side.View.BeginUpdate();
        try
        {
            side.View.Items.Clear();
            side.View.Items.AddRange(side.Paths.Select((path, i) =>
                new ListViewItem(new[] { (i + 1).ToString(), Path.GetFileName(path),
                    pairs != null && i < pairs.Count ? Path.GetFileName(pairs[i].To) : "" }) { ToolTipText = path }
            ).ToArray());
        }
        finally { side.View.EndUpdate(); }
    }

    static string Validate(List<Change> pairs, List<Change> changes, IEnumerable<string> source)
    {
        var outputs = new HashSet<string>(PathComparer);
        var moving = new HashSet<string>(changes.Select(c => c.From), PathComparer);
        var reference = new HashSet<string>(source, PathComparer);
        foreach (var pair in pairs)
        {
            if (!File.Exists(pair.From)) return T("Missing", Path.GetFileName(pair.From));
            if (!outputs.Add(pair.To)) return T("Duplicate", Path.GetFileName(pair.To));
        }
        foreach (var change in changes)
        {
            if (reference.Contains(change.From))
                return T("Shared", Path.GetFileName(change.From));
            if (Directory.Exists(change.To) || (File.Exists(change.To) && !moving.Contains(change.To)))
                return T("Exists", Path.GetFileName(change.To));
        }
        return null;
    }

    static string NewTemp(string path)
    {
        return Path.Combine(Path.GetDirectoryName(path), ".rename-" + Guid.NewGuid().ToString("N") + ".tmp");
    }

    static void Execute(List<Change> changes)
    {
        var staged = new List<Change>();
        var completed = new List<Change>();
        try
        {
            foreach (var change in changes)
            {
                change.Temp = NewTemp(change.From);
                File.Move(change.From, change.Temp);
                staged.Add(change);
            }
            foreach (var change in staged)
            {
                File.Move(change.Temp, change.To);
                completed.Add(change);
            }
        }
        catch (Exception error)
        {
            var recovery = new List<string>();
            var current = staged.ToDictionary(c => c, c => c.Temp);
            foreach (var change in completed)
            {
                current[change] = change.To;
                try { File.Move(change.To, change.Temp); current[change] = change.Temp; }
                catch (Exception) { }
            }
            foreach (var change in staged.Where(c => current[c] == c.Temp))
            {
                try { File.Move(change.Temp, change.From); current[change] = change.From; }
                catch (Exception) { }
            }
            foreach (var change in staged.Where(c => current[c] != c.From))
                recovery.Add(current[change] + " → " + change.From);

            throw new IOException(error.Message + (recovery.Count == 0
                ? "\n" + T("Restored")
                : "\n" + T("Recovery") + "\n" + string.Join("\n", recovery)), error);
        }
    }

    void ApplyChanges()
    {
        RefreshPlan();
        if (!apply.Enabled) return;
        int count = plan.Count;
        if (MessageBox.Show(this, T("Confirm", count), Text,
            MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;

        var target = toRight.Checked ? right : left;
        var source = toRight.Checked ? left : right;
        string problem = Validate(MakePlan(source.Paths, target.Paths), plan, source.Paths);
        if (problem != null) { RefreshPlan(); return; }
        try
        {
            Execute(plan);
            var names = plan.ToDictionary(c => c.From, c => c.To, PathComparer);
            for (int i = 0; i < target.Paths.Count; i++)
            {
                string name;
                if (names.TryGetValue(target.Paths[i], out name)) target.Paths[i] = name;
            }
            RefreshPlan();
            status.Text = T("Done", count);
        }
        catch (Exception error)
        {
            MessageBox.Show(this, error.Message, T("Failed"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            RefreshPlan();
        }
    }

    static int SelfTest()
    {
        var directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")));
        try
        {
            string a = Path.Combine(directory.FullName, "A.srt");
            string b = Path.Combine(directory.FullName, "B.srt");
            File.WriteAllText(a, "first");
            File.WriteAllText(b, "second");
            var source = new List<string> { "B.mp4", "A.mkv" };
            var pairs = MakePlan(source, new List<string> { a, b });
            if (Validate(pairs, pairs, source) != null) return 1;
            Execute(pairs);
            if (File.ReadAllText(a) != "second" || File.ReadAllText(b) != "first") return 2;
            var collision = MakePlan(new List<string> { "B.mp4" }, new List<string> { a });
            if (Validate(collision, collision, source) == null) return 3;
            try { Execute(collision); return 4; }
            catch (IOException) { }
            if (File.ReadAllText(a) != "second" || File.ReadAllText(b) != "first") return 5;
            if (StrCmpLogicalW("2.mp4", "10.mp4") >= 0) return 6;
            using (var window = new RenameWindow())
            {
                if (window.Text != "Subtitle Batch Renamer") return 7;
                for (int i = 0; i < 5; i++)
                {
                    window.SetLanguage(i);
                    if (window.apply.Text != Strings["Apply"][i]) return 8;
                    if (window.left.View.Columns[1].Text != Strings["Current"][i]) return 9;
                    if (window.status.Text != Strings["Empty"][i]) return 10;
                    foreach (string key in Strings.Keys) T(key, "sample");
                }
            }
            return 0;
        }
        finally
        {
            foreach (var file in directory.GetFiles()) file.Delete();
            directory.Delete();
        }
    }
}

