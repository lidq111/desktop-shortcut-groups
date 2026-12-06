using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
using Timer = System.Windows.Forms.Timer;

[assembly: System.Reflection.AssemblyTitle("Desktop Shortcut Groups")]
[assembly: System.Reflection.AssemblyProduct("Desktop Shortcut Groups")]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]
[assembly: System.Reflection.AssemblyInformationalVersion("1.0.1")]
[assembly: System.Reflection.AssemblyFileVersion("3.4.1.0")]

namespace RemoteShortcutPanel
{
    internal static class Program
    {
        internal const string Title = "桌面分组设置";
        internal const string PanelArgument = "--panel";
        internal const string GroupMutexName = @"Local\RemoteShortcutPanel.Setup";

        [STAThread]
        private static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.OleRequired();

            var appRoot = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "RemoteShortcutPanel");
            var desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);

            try
            {
                if (args.Length >= 2 && args[0] == PanelArgument)
                {
                    var group = Path.GetFullPath(args[1]);
                    if (!Installation.IsGroupDirectory(appRoot, group))
                        throw new IOException("找不到这个分组。请重新打开桌面分组设置。");

                    ShortcutDropResult drop = null;
                    var anchor = Cursor.Position;
                    if (args.Length > 2)
                        drop = Installation.DropIntoGroup(appRoot, desktop, group, args.Skip(2));

                    var panelName = @"Local\RemoteShortcutPanel.Panel." + Path.GetFileName(group).ToUpperInvariant();
                    using (var panelMutex = new Mutex(false, panelName))
                    {
                        bool acquired;
                        try { acquired = panelMutex.WaitOne(0); }
                        catch (AbandonedMutexException) { acquired = true; }
                        if (acquired)
                        {
                            try
                            {
                                using (var panel = new ShortcutPanel(appRoot, desktop, group, drop, anchor))
                                    Application.Run(panel);
                            }
                            finally { panelMutex.ReleaseMutex(); }
                        }
                    }
                }
                else
                {
                    Installation.RefreshInstalledRuntime(appRoot, Application.ExecutablePath);
                    Application.Run(new SetupForm(appRoot, desktop, Application.ExecutablePath));
                }
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    internal sealed class SetupForm : Form
    {
        private const string ShortcutRowsFormat = "DesktopGroupPanel.ShortcutRows";
        private const string RemoveText = "移除选中（也可拖到这里）";
        private readonly string root;
        private readonly string desktop;
        private readonly string installer;
        private readonly List<string> sources = new List<string>();
        private readonly TextBox groupName;
        private readonly ShortcutListBox shortcutList;
        private readonly PictureBox iconPreview;
        private readonly Button resetIcon;
        private readonly Button remove;
        private readonly Button save;
        private readonly Button newGroup;
        private readonly Button desktopMenu;
        private readonly CheckBox moveOriginals;
        private GroupReference existing;
        private string customIcon;
        private Rectangle dragThreshold;
        private int[] dragRows;
        private int[] activeDragRows;

        internal SetupForm(string root, string desktop, string installer)
        {
            this.root = root;
            this.desktop = desktop;
            this.installer = installer;

            Text = Program.Title;
            Icon = Icon.ExtractAssociatedIcon(installer);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Microsoft YaHei UI", 9F);
            ClientSize = new Size(510, 405);

            AddLabel("分组名称", 18, 24);
            groupName = new TextBox {
                Location = new Point(88, 20), Width = 224, AccessibleName = "分组名称"
            };
            groupName.TextChanged += delegate { UpdateButtons(); };
            Controls.Add(groupName);
            AddButton("编辑已有分组…", 325, 17, 166, OpenGroup);

            AddLabel("组内快捷方式（可将桌面或资源管理器里的快捷方式拖入列表）", 18, 66);
            shortcutList = new ShortcutListBox {
                Location = new Point(18, 88), Size = new Size(473, 133),
                SelectionMode = SelectionMode.MultiExtended, HorizontalScrollbar = true,
                AccessibleName = "组内快捷方式", AllowDrop = true
            };
            shortcutList.SelectedIndexChanged += delegate { UpdateButtons(); };
            shortcutList.DragEnter += OnShortcutDragOver;
            shortcutList.DragOver += OnShortcutDragOver;
            shortcutList.DragLeave += delegate { shortcutList.BackColor = SystemColors.Window; };
            shortcutList.DragDrop += OnShortcutDrop;
            shortcutList.MouseDown += PrepareShortcutDrag;
            shortcutList.MouseMove += StartShortcutDrag;
            shortcutList.MouseUp += delegate { dragRows = null; };
            Controls.Add(shortcutList);
            AddButton("添加快捷方式…", 18, 225, 133, AddShortcuts);
            remove = AddButton(RemoveText, 160, 225, 183, RemoveSelected);
            remove.AllowDrop = true;
            remove.DragEnter += OnRemoveDragOver;
            remove.DragOver += OnRemoveDragOver;
            remove.DragLeave += delegate { remove.Text = RemoveText; };
            remove.DragDrop += OnRemoveDrop;

            AddLabel("桌面图标", 18, 282);
            iconPreview = new PictureBox {
                Location = new Point(88, 269), Size = new Size(42, 42),
                SizeMode = PictureBoxSizeMode.CenterImage, AccessibleName = "桌面图标预览"
            };
            Controls.Add(iconPreview);
            AddButton("选择图片…", 143, 275, 105, SelectIcon);
            resetIcon = AddButton("使用默认", 257, 275, 92, delegate { SetIcon(null); });
            desktopMenu = AddButton("添加右键菜单", 358, 275, 133, ToggleDesktopMenu);

            moveOriginals = new CheckBox {
                AutoSize = true, Location = new Point(18, 326), Checked = true,
                Text = "将所选的个人桌面快捷方式移入分组"
            };
            Controls.Add(moveOriginals);

            newGroup = AddButton("新建其他分组", 18, 360, 133, delegate { StartNewGroup(); });
            save = AddButton("创建桌面图标", 264, 360, 133, Save);
            AcceptButton = save;

            var close = new Button {
                Text = "关闭", DialogResult = DialogResult.Cancel,
                Size = new Size(85, 30), Location = new Point(406, 360)
            };
            Controls.Add(close);
            CancelButton = close;

            SetIcon(null);
            UpdateDesktopMenuButton();
            UpdateButtons();
        }

        private void AddLabel(string text, int x, int y)
        {
            Controls.Add(new Label { Text = text, AutoSize = true, Location = new Point(x, y) });
        }

        private Button AddButton(string text, int x, int y, int width, EventHandler onClick)
        {
            var button = new Button { Text = text, Location = new Point(x, y), Size = new Size(width, 30) };
            button.Click += onClick;
            Controls.Add(button);
            return button;
        }

        private void UpdateDesktopMenuButton()
        {
            desktopMenu.Text = DesktopGroupMenu.IsEnabled(Path.Combine(root, Installation.Runtime)) ?
                "移除右键菜单" : "添加右键菜单";
        }

        private void ToggleDesktopMenu(object sender, EventArgs args)
        {
            try
            {
                var runtime = Path.Combine(root, Installation.Runtime);
                if (DesktopGroupMenu.IsEnabled(runtime))
                {
                    DesktopGroupMenu.Remove(runtime);
                }
                else
                {
                    runtime = Installation.EnsureGroupRuntime(root, installer);
                    DesktopGroupMenu.Add(runtime);
                    MessageBox.Show(this, "右击桌面空白处，在「显示更多选项」中选择「新建桌面分组」。",
                        Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                UpdateDesktopMenuButton();
            }
            catch (Exception error)
            {
                ShowError(error);
            }
        }

        private void AddShortcuts(object sender, EventArgs args)
        {
            using (var picker = new OpenFileDialog {
                Title = "选择软件或游戏的快捷方式",
                Filter = "快捷方式 (*.lnk;*.url)|*.lnk;*.url", Multiselect = true,
                InitialDirectory = desktop, CheckFileExists = true, DereferenceLinks = false, RestoreDirectory = true
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;

                AddPaths(picker.FileNames);
            }
        }

        private void RemoveSelected(object sender, EventArgs args)
        {
            RemoveRows(shortcutList.SelectedIndices.Cast<int>());
        }

        private void AddPaths(IEnumerable<string> paths)
        {
            foreach (var path in paths)
            {
                if (Installation.IsShortcut(path) && File.Exists(path) &&
                    !sources.Contains(path, StringComparer.OrdinalIgnoreCase))
                {
                    sources.Add(path);
                    shortcutList.Items.Add(Path.GetFileNameWithoutExtension(path));
                }
            }
            UpdateButtons();
        }

        private void RemoveRows(IEnumerable<int> rows)
        {
            foreach (int index in rows.OrderByDescending(index => index).ToArray())
            {
                sources.RemoveAt(index);
                shortcutList.Items.RemoveAt(index);
            }
            UpdateButtons();
        }

        private void OnShortcutDragOver(object sender, DragEventArgs args)
        {
            var canAdd = ShortcutDrag.ReadDroppedPaths(args).Any(path => Installation.IsShortcut(path) &&
                !sources.Contains(path, StringComparer.OrdinalIgnoreCase));
            args.Effect = canAdd ? DragDropEffects.Copy : DragDropEffects.None;
            shortcutList.BackColor = canAdd ? SystemColors.Info : SystemColors.Window;
        }

        private void OnShortcutDrop(object sender, DragEventArgs args)
        {
            var count = sources.Count;
            AddPaths(ShortcutDrag.ReadDroppedPaths(args));
            shortcutList.BackColor = SystemColors.Window;
            args.Effect = sources.Count > count ? DragDropEffects.Copy : DragDropEffects.None;
        }

        private void PrepareShortcutDrag(object sender, MouseEventArgs args)
        {
            dragRows = null;
            if (args.Button != MouseButtons.Left)
                return;

            var row = shortcutList.IndexFromPoint(args.Location);
            if (row == ListBox.NoMatches || !shortcutList.GetItemRectangle(row).Contains(args.Location))
                return;

            dragRows = shortcutList.RowsForDrag(row);
            var dragSize = SystemInformation.DragSize;
            dragThreshold = new Rectangle(args.X - dragSize.Width / 2, args.Y - dragSize.Height / 2,
                dragSize.Width, dragSize.Height);
        }

        private void StartShortcutDrag(object sender, MouseEventArgs args)
        {
            if (dragRows == null || args.Button != MouseButtons.Left || dragThreshold.Contains(args.Location))
                return;

            activeDragRows = dragRows;
            dragRows = null;
            try
            {
                shortcutList.DoDragDrop(new DataObject(ShortcutRowsFormat, String.Empty), DragDropEffects.Move);
            }
            finally
            {
                activeDragRows = null;
                remove.Text = RemoveText;
            }
        }

        private bool CanRemoveDrop(DragEventArgs args)
        {
            return activeDragRows != null && args.Data != null && (args.AllowedEffect & DragDropEffects.Move) != 0 &&
                args.Data.GetDataPresent(ShortcutRowsFormat, false);
        }

        private void OnRemoveDragOver(object sender, DragEventArgs args)
        {
            var canRemove = CanRemoveDrop(args);
            args.Effect = canRemove ? DragDropEffects.Move : DragDropEffects.None;
            remove.Text = canRemove ? "松开以移除" : RemoveText;
        }

        private void OnRemoveDrop(object sender, DragEventArgs args)
        {
            var canRemove = CanRemoveDrop(args);
            if (canRemove)
                RemoveRows(activeDragRows);
            remove.Text = RemoveText;
            args.Effect = canRemove ? DragDropEffects.Move : DragDropEffects.None;
        }

        private void SelectIcon(object sender, EventArgs args)
        {
            using (var picker = new OpenFileDialog {
                Title = "选择桌面图标", Filter = "图片和图标 (*.ico;*.png;*.jpg;*.jpeg)|*.ico;*.png;*.jpg;*.jpeg",
                CheckFileExists = true, RestoreDirectory = true
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;
                try { SetIcon(picker.FileName); }
                catch (Exception error) { ShowError(error); }
            }
        }

        private void SetIcon(string path)
        {
            var preview = path == null ? Icon.ToBitmap() : GroupIcon.ReadPreview(path);
            var old = iconPreview.Image;
            iconPreview.Image = preview;
            customIcon = path;
            if (old != null)
                old.Dispose();
            UpdateButtons();
        }

        private void OpenGroup(object sender, EventArgs args)
        {
            using (var picker = new OpenFileDialog {
                Title = "选择桌面上的分组图标", Filter = "桌面分组图标 (*.lnk)|*.lnk",
                InitialDirectory = desktop, CheckFileExists = true, DereferenceLinks = false, RestoreDirectory = true
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;

                try { LoadGroup(Installation.OpenGroup(root, desktop, picker.FileName)); }
                catch (Exception error) { ShowError(error); }
            }
        }

        private void LoadGroup(GroupReference group)
        {
            var paths = group.ShortcutPaths;
            var icon = Path.Combine(group.GroupPath, GroupIcon.FileName);
            SetIcon(File.Exists(icon) ? icon : null);
            existing = group;
            groupName.Text = Path.GetFileNameWithoutExtension(group.LinkPath);
            groupName.ReadOnly = true;
            sources.Clear();
            sources.AddRange(paths);
            shortcutList.Items.Clear();
            shortcutList.Items.AddRange(paths.Select(Path.GetFileNameWithoutExtension).Cast<object>().ToArray());
            UpdateButtons();
        }

        private void StartNewGroup()
        {
            existing = null;
            groupName.ReadOnly = false;
            groupName.Clear();
            sources.Clear();
            shortcutList.Items.Clear();
            SetIcon(null);
            groupName.Focus();
        }

        private void UpdateButtons()
        {
            remove.Enabled = shortcutList.SelectedItems.Count > 0;
            resetIcon.Enabled = customIcon != null;
            newGroup.Visible = existing != null;
            save.Text = existing == null ? "创建桌面图标" : "保存分组";
            save.Enabled = !String.IsNullOrWhiteSpace(groupName.Text) && (sources.Count > 0 || existing != null);
        }

        private void Save(object sender, EventArgs args)
        {
            try
            {
                using (var mutex = new Mutex(false, Program.GroupMutexName))
                {
                    bool acquired;
                    try { acquired = mutex.WaitOne(0); }
                    catch (AbandonedMutexException) { acquired = true; }

                    if (!acquired)
                        throw new IOException("另一个设置窗口正在保存，请稍后再试。");

                    try
                    {
                        var result = Installation.SaveGroup(root, desktop, installer, groupName.Text,
                            sources.ToArray(), customIcon, moveOriginals.Checked, existing);
                        using (var notice = new SavedGroupDialog(result, Font))
                            notice.ShowDialog(this);
                        if (existing == null)
                            StartNewGroup();
                        else
                            LoadGroup(new GroupReference(result.LinkPath, result.GroupPath));
                    }
                    finally { mutex.ReleaseMutex(); }
                }
            }
            catch (Exception error)
            {
                ShowError(error);
            }
        }

        private void ShowError(Exception error)
        {
            MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && iconPreview != null && iconPreview.Image != null)
                iconPreview.Image.Dispose();
            base.Dispose(disposing);
        }
    }

    internal sealed class SavedGroupDialog : Form
    {
        internal SavedGroupDialog(InstallResult result, Font font)
        {
            Text = "分组已保存";
            Font = font;
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ShowInTaskbar = false;
            MaximizeBox = false;
            MinimizeBox = false;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            var title = Path.GetFileNameWithoutExtension(result.LinkPath);
            var message = "桌面图标「" + title + "」已保存。双击它即可打开分组。";
            if (result.MovedCount > 0)
                message += "\r\n\r\n已移入 " + result.MovedCount + " 个个人桌面快捷方式。";
            message += "\r\n\r\n分组文件夹\r\n" + result.GroupPath;

            var content = new TableLayoutPanel {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1,
                RowCount = 2, Dock = DockStyle.Fill, Padding = new Padding(16)
            };
            content.Controls.Add(new Label {
                Text = message, AutoSize = true, MinimumSize = new Size(330, 0),
                MaximumSize = new Size(440, 0), Margin = new Padding(3, 3, 3, 12)
            });

            var locate = new Button { Text = "定位桌面图标", AutoSize = true, MinimumSize = new Size(116, 32) };
            locate.Click += delegate {
                try
                {
                    DesktopShell.SelectShortcut(result.LinkPath);
                    DialogResult = DialogResult.OK;
                }
                catch (Exception error)
                {
                    MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };
            var done = new Button {
                Text = "完成", DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(75, 32)
            };
            var buttons = new FlowLayoutPanel {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false, Anchor = AnchorStyles.Right, Margin = Padding.Empty
            };
            buttons.Controls.Add(locate);
            buttons.Controls.Add(done);
            content.Controls.Add(buttons);
            Controls.Add(content);
            AcceptButton = done;
            CancelButton = done;
        }
    }

    internal sealed class ShortcutListBox : ListBox
    {
        private int[] selectedBeforePress;

        protected override void WndProc(ref Message message)
        {
            const int LeftButtonDown = 0x0201;
            if (message.Msg == LeftButtonDown)
            {
                var selectionModifiers = ModifierKeys & (Keys.Shift | Keys.Control);
                selectedBeforePress = selectionModifiers == Keys.None ? SelectedIndices.Cast<int>().ToArray() : null;
            }
            base.WndProc(ref message);
        }

        internal int[] RowsForDrag(int row)
        {
            if (selectedBeforePress != null && Array.IndexOf(selectedBeforePress, row) >= 0)
                return selectedBeforePress;
            return GetSelected(row) ? SelectedIndices.Cast<int>().ToArray() : new[] { row };
        }
    }

    internal sealed class GroupReference
    {
        internal readonly string LinkPath;
        internal readonly string GroupPath;
        internal readonly string[] ShortcutPaths;

        internal GroupReference(string linkPath, string groupPath)
        {
            LinkPath = linkPath;
            GroupPath = groupPath;
            ShortcutPaths = Installation.ReadGroup(groupPath);
        }
    }

    internal sealed class InstallResult
    {
        internal readonly string LinkPath;
        internal readonly string GroupPath;
        internal readonly int MovedCount;

        internal InstallResult(string linkPath, string groupPath, int movedCount)
        {
            LinkPath = linkPath;
            GroupPath = groupPath;
            MovedCount = movedCount;
        }
    }

    internal sealed class ShortcutDropResult
    {
        internal readonly string[] Paths;
        internal readonly string Message;

        internal ShortcutDropResult(string[] added, string[] existing, int moved)
        {
            Paths = added.Length == 0 ? existing : added;
            var action = moved > 0 && moved == added.Length ? "已移入" : "已添加";
            if (added.Length == 0)
                Message = existing.Length == 1 ? "「" + Path.GetFileNameWithoutExtension(existing[0]) + "」已在分组中" : "这些快捷方式已在分组中";
            else
            {
                var label = added.Length == 1 ? "「" + Path.GetFileNameWithoutExtension(added[0]) + "」" :
                    " " + added.Length + " 个快捷方式";
                Message = action + label;
            }
        }
    }

    internal static class Installation
    {
        internal const string Runtime = "DesktopGroupPanel-v3.exe";
        private const string PreviousRuntime = "DesktopGroupPanel.exe";
        private const string LegacyRuntime = "RemoteShortcutPanel.exe";
        private const string GroupsFolder = "快捷方式";

        internal static bool SamePath(string first, string second)
        {
            return !String.IsNullOrWhiteSpace(first) && !String.IsNullOrWhiteSpace(second) &&
                String.Equals(Path.GetFullPath(first).TrimEnd('\\'), Path.GetFullPath(second).TrimEnd('\\'),
                    StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsGroupDirectory(string root, string directory)
        {
            return SamePath(Path.GetDirectoryName(directory), Path.Combine(root, GroupsFolder)) &&
                Directory.Exists(directory);
        }

        internal static string[] ReadGroup(string group)
        {
            return Directory.GetDirectories(group).Where(path => SlotNumber(path) > 0 || IsInterruptedDrop(path))
                .OrderBy(path => SlotNumber(path) == 0 ? Int32.MaxValue : SlotNumber(path))
                .SelectMany(path => Directory.GetFiles(path, "*", SearchOption.AllDirectories)
                    .Where(IsShortcut).OrderBy(file => file, StringComparer.Ordinal)).ToArray();
        }

        private static bool IsInterruptedDrop(string path)
        {
            var label = Path.GetFileName(path);
            Guid identifier;
            return label.StartsWith(".drop-", StringComparison.Ordinal) &&
                Guid.TryParseExact(label.Substring(6), "N", out identifier);
        }

        private static int SlotNumber(string path)
        {
            int number;
            return Int32.TryParse(Path.GetFileName(path), NumberStyles.None,
                CultureInfo.InvariantCulture, out number) ? number : 0;
        }

        internal static ShortcutDropResult DropIntoGroup(string root, string desktop, string group, IEnumerable<string> files)
        {
            var publicDesktop = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
            using (var mutex = new Mutex(false, Program.GroupMutexName))
            {
                bool acquired;
                try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(5)); }
                catch (AbandonedMutexException) { acquired = true; }
                if (!acquired)
                    throw new IOException("分组正在保存，请稍后再拖入快捷方式。");

                try { return AddDroppedShortcuts(root, desktop, group, files, publicDesktop); }
                finally { mutex.ReleaseMutex(); }
            }
        }

        internal static ShortcutDropResult AddDroppedShortcuts(string root, string desktop, string group, IEnumerable<string> input,
            string publicDesktop = null)
        {
            if (!IsGroupDirectory(root, group))
                throw new IOException("找不到要添加到的分组。");

            var shell = CreateShell();
            var sources = input.Where(path => Path.IsPathRooted(path) && IsShortcut(path) && File.Exists(path))
                .Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase)
                .Where(path => FindOwnedGroup(shell, root, path) == null).ToArray();
            if (sources.Length == 0)
                throw new IOException("请拖入软件或游戏的快捷方式（.lnk 或 .url）。");

            var current = ReadGroup(group).ToList();
            var batchNumber = Directory.GetDirectories(group).Select(SlotNumber).DefaultIfEmpty().Max() + 1;
            var batch = Path.Combine(group, batchNumber.ToString("D6", CultureInfo.InvariantCulture));
            var added = new List<string>();
            var duplicates = new List<string>();
            var moved = new List<KeyValuePair<string, string>>();
            var copied = new List<string>();
            var folders = new List<string>();
            try
            {
                foreach (var source in sources)
                {
                    var sourceFolder = Path.GetDirectoryName(source);
                    var moveSource = SamePath(sourceFolder, desktop) || SamePath(sourceFolder, publicDesktop);
                    var match = current.FirstOrDefault(path => SameShortcut(path, source));
                    if (match != null)
                    {
                        if (moveSource && !SamePath(match, source))
                        {
                            // Keep the exact incoming shortcut for recovery and keep a single panel tile.
                            var archive = Path.Combine(group, ".desktop-originals", Guid.NewGuid().ToString("N"));
                            Directory.CreateDirectory(archive);
                            var archived = Path.Combine(archive, Path.GetFileName(source));
                            File.Move(source, archived);
                            moved.Add(new KeyValuePair<string, string>(source, archived));
                            if (!added.Contains(match, StringComparer.OrdinalIgnoreCase))
                                added.Add(match);
                        }
                        else if (!duplicates.Contains(match, StringComparer.OrdinalIgnoreCase))
                        {
                            duplicates.Add(match);
                        }
                        continue;
                    }

                    var slot = (folders.Count + 1).ToString("D6", CultureInfo.InvariantCulture);
                    // Move directly into a readable slot. An interruption cannot strand the file in staging.
                    var folder = Directory.CreateDirectory(Path.Combine(batch, slot)).FullName;
                    folders.Add(folder);
                    var destination = Path.Combine(folder, Path.GetFileName(source));
                    if (moveSource)
                    {
                        File.Move(source, destination);
                        moved.Add(new KeyValuePair<string, string>(source, destination));
                    }
                    else
                    {
                        File.Copy(source, destination);
                        copied.Add(destination);
                    }
                    current.Add(destination);
                    added.Add(destination);
                }
            }
            catch (Exception error)
            {
                foreach (var path in copied)
                {
                    try { File.Delete(path); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
                RestoreMovedShortcuts(moved, batch, error);
                foreach (var folder in folders)
                    TryRemoveEmptyDirectory(folder);
                TryRemoveEmptyDirectory(batch);
                throw;
            }

            if (moved.Any(entry => SamePath(Path.GetDirectoryName(entry.Key), desktop)))
                DesktopShell.NotifyDirectoryUpdated(desktop);
            if (moved.Any(entry => SamePath(Path.GetDirectoryName(entry.Key), publicDesktop)))
                DesktopShell.NotifyDirectoryUpdated(publicDesktop);
            return new ShortcutDropResult(added.ToArray(), duplicates.ToArray(), moved.Count);
        }

        private static bool SameShortcut(string existing, string incoming)
        {
            if (SamePath(existing, incoming))
                return true;
            if (!String.Equals(Path.GetFileName(existing), Path.GetFileName(incoming), StringComparison.OrdinalIgnoreCase))
                return false;
            var first = new FileInfo(existing);
            var second = new FileInfo(incoming);
            return first.Exists && second.Exists && first.Length == second.Length &&
                File.ReadAllBytes(existing).SequenceEqual(File.ReadAllBytes(incoming));
        }

        private static void TryRemoveEmptyDirectory(string path)
        {
            try { Directory.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static GroupReference OpenGroup(string root, string desktop, string link)
        {
            if (!SamePath(Path.GetDirectoryName(link), desktop))
                throw new IOException("请选择个人桌面上的分组图标。");

            var group = FindOwnedGroup(CreateShell(), root, link);
            if (group == null)
                throw new IOException("请选择由桌面分组设置创建的图标，例如「远程」或「游戏」。");

            return new GroupReference(link, group);
        }

        internal static InstallResult SaveGroup(
            string root, string desktop, string installer, string name, string[] input,
            string customIcon, bool moveOriginals, GroupReference existing)
        {
            name = name.Trim();
            if (name.Length == 0 || name.EndsWith(".", StringComparison.Ordinal) ||
                name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                Regex.IsMatch(name, @"^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(\.|$)", RegexOptions.IgnoreCase))
                throw new IOException("请输入可以用于 Windows 文件名的分组名称。");

            var sources = input.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            if ((sources.Length == 0 && existing == null) || sources.Any(path => !File.Exists(path) || !IsShortcut(path)))
                throw new IOException("请添加至少一个可用的 Windows 快捷方式（.lnk 或 .url）。");

            Directory.CreateDirectory(root);
            var executable = Path.Combine(root, Runtime);
            var shell = CreateShell();
            foreach (var path in sources)
            {
                if (FindOwnedGroup(shell, root, path) != null)
                    throw new IOException("请选择软件或游戏本身的快捷方式。");
            }

            var linkPath = existing == null ? ChooseDesktopLink(desktop, name) : existing.LinkPath;
            CheckEdit(shell, root, desktop, existing);
            EnsureRuntime(executable, installer);

            var group = Path.Combine(root, GroupsFolder, Guid.NewGuid().ToString("N").Substring(0, 12));
            var tempLink = Path.Combine(desktop, ".desktop-group-" + Guid.NewGuid().ToString("N") + ".lnk");
            var moved = new List<KeyValuePair<string, string>>();
            try
            {
                Directory.CreateDirectory(group);
                var iconPath = executable;
                if (customIcon != null)
                {
                    iconPath = Path.Combine(group, GroupIcon.FileName);
                    GroupIcon.Save(customIcon, iconPath);
                }

                for (int index = 0; index < sources.Length; index++)
                {
                    var source = sources[index];
                    var slot = Directory.CreateDirectory(Path.Combine(group, (index + 1).ToString("D6")));
                    var destination = Path.Combine(slot.FullName, Path.GetFileName(source));
                    if (moveOriginals && SamePath(Path.GetDirectoryName(source), desktop))
                    {
                        File.Move(source, destination);
                        moved.Add(new KeyValuePair<string, string>(source, destination));
                    }
                    else
                    {
                        File.Copy(source, destination);
                    }
                }

                dynamic shellObject = shell;
                dynamic link = shellObject.CreateShortcut(tempLink);
                link.TargetPath = executable;
                link.WorkingDirectory = root;
                link.Arguments = Program.PanelArgument + " \"" + group + "\"";
                link.IconLocation = iconPath + ",0";
                link.Description = "打开「" + name + "」桌面分组";
                link.Save();

                if (existing == null)
                {
                    File.Move(tempLink, linkPath);
                }
                else
                {
                    CheckEdit(shell, root, desktop, existing);
                    File.Replace(tempLink, linkPath, null);
                }

            }
            catch (Exception error)
            {
                RestoreMovedShortcuts(moved, group, error);
                throw;
            }
            finally
            {
                try { File.Delete(tempLink); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
            DesktopShell.NotifyShortcutSaved(linkPath, existing != null);
            return new InstallResult(linkPath, group, moved.Count);
        }

        internal static bool IsShortcut(string path)
        {
            var extension = Path.GetExtension(path);
            return String.Equals(extension, ".lnk", StringComparison.OrdinalIgnoreCase) ||
                String.Equals(extension, ".url", StringComparison.OrdinalIgnoreCase);
        }

        private static void RestoreMovedShortcuts(IEnumerable<KeyValuePair<string, string>> moved, string folder, Exception error)
        {
            bool restored = true;
            foreach (var entry in moved)
            {
                try { File.Move(entry.Value, entry.Key); }
                catch (IOException) { restored = false; }
                catch (UnauthorizedAccessException) { restored = false; }
            }
            if (!restored)
                throw new IOException(error.Message + "\r\n\r\n可从这里找回已移入的快捷方式\r\n" + folder, error);
        }

        internal static void RefreshInstalledRuntime(string root, string installer)
        {
            var executable = Path.Combine(root, Runtime);
            if (File.Exists(executable))
                EnsureRuntime(executable, installer);
        }

        internal static string EnsureGroupRuntime(string root, string installer)
        {
            Directory.CreateDirectory(root);
            var executable = Path.Combine(root, Runtime);
            EnsureRuntime(executable, installer);
            return executable;
        }

        private static void EnsureRuntime(string executable, string installer)
        {
            if (SamePath(executable, installer))
                return;

            if (!File.Exists(executable))
            {
                File.Copy(installer, executable);
                return;
            }

            var current = ReadVersion(executable);
            if (ReadVersion(installer) <= current)
                return;

            var next = executable + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.Copy(installer, next);
                File.Replace(next, executable, null);
            }
            finally
            {
                try { File.Delete(next); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

        private static Version ReadVersion(string executable)
        {
            var version = FileVersionInfo.GetVersionInfo(executable);
            return new Version(version.FileMajorPart, version.FileMinorPart, version.FileBuildPart, version.FilePrivatePart);
        }

        private static string ChooseDesktopLink(string desktop, string name)
        {
            var sharedDesktop = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
            for (int number = 1; ; number++)
            {
                var label = number == 1 ? name : name + " (" + number + ")";
                if (!Conflicts(desktop, label) && !Conflicts(sharedDesktop, label))
                    return Path.Combine(desktop, label + ".lnk");
            }
        }

        private static bool Conflicts(string desktop, string label)
        {
            var path = Path.Combine(desktop, label);
            return Directory.Exists(path) || File.Exists(path + ".lnk") || File.Exists(path + ".url");
        }

        private static object CreateShell()
        {
            return Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell", true));
        }

        private static void CheckEdit(object shell, string root, string desktop, GroupReference existing)
        {
            if (existing != null &&
                (!SamePath(Path.GetDirectoryName(existing.LinkPath), desktop) ||
                !SamePath(FindOwnedGroup(shell, root, existing.LinkPath), existing.GroupPath) ||
                !existing.ShortcutPaths.SequenceEqual(ReadGroup(existing.GroupPath), StringComparer.OrdinalIgnoreCase)))
                throw new IOException("桌面上的分组已被更改。请重新选择要编辑的分组。");
        }

        private static string FindOwnedGroup(object shell, string root, string path)
        {
            if (!File.Exists(path) || !String.Equals(Path.GetExtension(path), ".lnk", StringComparison.OrdinalIgnoreCase))
                return null;

            try
            {
                dynamic shellObject = shell;
                dynamic link = shellObject.CreateShortcut(path);
                string target = link.TargetPath;
                if (!SamePath(target, Path.Combine(root, Runtime)) &&
                    !SamePath(target, Path.Combine(root, PreviousRuntime)) &&
                    !SamePath(target, Path.Combine(root, LegacyRuntime)))
                    return null;

                string arguments = link.Arguments;
                var prefix = Program.PanelArgument + " \"";
                if (arguments == null || !arguments.StartsWith(prefix, StringComparison.Ordinal) ||
                    !arguments.EndsWith("\"", StringComparison.Ordinal))
                    return null;

                var group = Path.GetFullPath(arguments.Substring(prefix.Length, arguments.Length - prefix.Length - 1));
                return IsGroupDirectory(root, group) ? group : null;
            }
            catch (ArgumentException) { return null; }
            catch (COMException) { return null; }
        }
    }

    internal static class DesktopShell
    {
        private const int ItemCreated = 0x00000002;
        private const int ItemUpdated = 0x00002000;
        private const int DirectoryUpdated = 0x00001000;
        private const uint UnicodePath = 0x0005;
        private const uint FlushWithoutWaiting = 0x2000;
        private const uint RunSynchronously = 0x0100;
        private const uint SuppressGenericError = 0x0400;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct ShellExecuteInfo
        {
            internal int Size;
            internal uint Mask;
            internal IntPtr Owner;
            internal string Verb;
            internal string File;
            internal string Parameters;
            internal string Directory;
            internal int Show;
            internal IntPtr Instance;
            internal IntPtr ItemIdList;
            internal string ClassName;
            internal IntPtr ClassKey;
            internal uint HotKey;
            internal IntPtr IconOrMonitor;
            internal IntPtr Process;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern void SHChangeNotify(int eventId, uint flags, string item, IntPtr other);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ShellExecuteExW(ref ShellExecuteInfo info);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern int SHParseDisplayName(string path, IntPtr context, out IntPtr item, uint attributes,
            IntPtr resultAttributes);

        [DllImport("shell32.dll")]
        private static extern int SHOpenFolderAndSelectItems(IntPtr item, uint count, IntPtr items, uint flags);

        internal static void NotifyShortcutSaved(string path, bool updated)
        {
            var flags = UnicodePath | FlushWithoutWaiting;
            SHChangeNotify(updated ? ItemUpdated : ItemCreated, flags, path, IntPtr.Zero);
            SHChangeNotify(DirectoryUpdated, flags, Path.GetDirectoryName(path), IntPtr.Zero);
        }

        internal static void NotifyDirectoryUpdated(string directory)
        {
            SHChangeNotify(DirectoryUpdated, UnicodePath | FlushWithoutWaiting, directory, IntPtr.Zero);
        }

        internal static void NotifyMenuChanged()
        {
            const int AssociationChanged = 0x08000000;
            SHChangeNotify(AssociationChanged, FlushWithoutWaiting, null, IntPtr.Zero);
        }

        internal static void SelectShortcut(string path)
        {
            if (!File.Exists(path))
                throw new IOException("这个桌面快捷方式已被移走。请在桌面文件夹中查找。");
            var item = ParsePath(path);
            try
            {
                Marshal.ThrowExceptionForHR(SHOpenFolderAndSelectItems(item, 0, IntPtr.Zero, 0));
            }
            finally { Marshal.FreeCoTaskMem(item); }
        }

        internal static IntPtr ParsePath(string path)
        {
            IntPtr item;
            Marshal.ThrowExceptionForHR(SHParseDisplayName(path, IntPtr.Zero, out item, 0, IntPtr.Zero));
            return item;
        }

        internal static void LaunchShortcut(string path, IntPtr owner)
        {
            if (!File.Exists(path))
                throw new IOException("找不到这个快捷方式，请在桌面分组设置里重新添加。");

            var request = new ShellExecuteInfo {
                Size = Marshal.SizeOf(typeof(ShellExecuteInfo)),
                Mask = RunSynchronously | SuppressGenericError,
                Owner = owner,
                File = path,
                Directory = StartDirectory(path),
                Show = 1
            };
            if (!ShellExecuteExW(ref request))
            {
                var error = Marshal.GetLastWin32Error();
                if (error == 0)
                    throw new IOException("Windows 未能打开这个快捷方式。");
                throw new Win32Exception(error);
            }
        }

        private static string StartDirectory(string path)
        {
            if (String.Equals(Path.GetExtension(path), ".lnk", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    dynamic shell = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell", true));
                    dynamic link = shell.CreateShortcut(path);
                    string workingDirectory = link.WorkingDirectory;
                    if (!String.IsNullOrWhiteSpace(workingDirectory))
                    {
                        var directory = Environment.ExpandEnvironmentVariables(workingDirectory.Trim('"'));
                        if (Directory.Exists(directory))
                            return directory;
                    }
                }
                catch (COMException) { }
            }
            return Path.GetDirectoryName(path);
        }
    }

    internal static class GroupIcon
    {
        internal const string FileName = "分组图标.ico";
        private static readonly int[] Sizes = { 16, 24, 32, 48, 64, 128, 256 };

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr LoadImage(IntPtr module, string name, uint type, int width, int height, uint flags);

        internal static Bitmap ReadPreview(string path)
        {
            using (var image = ReadImage(path))
                return RenderFrame(image, FindArtwork(image), 36);
        }

        internal static void Save(string path, string destination)
        {
            var frames = new List<byte[]>();
            using (var image = ReadImage(path))
            {
                var artwork = FindArtwork(image);
                foreach (int size in Sizes)
                {
                    using (var bitmap = RenderFrame(image, artwork, size))
                    using (var buffer = new MemoryStream())
                    {
                        if (size == 256)
                            bitmap.Save(buffer, ImageFormat.Png);
                        else
                            WriteBitmapFrame(bitmap, buffer);
                        frames.Add(buffer.ToArray());
                    }
                }
            }

            using (var output = new BinaryWriter(File.Create(destination)))
            {
                output.Write((ushort)0);
                output.Write((ushort)1);
                output.Write((ushort)frames.Count);
                int offset = 6 + 16 * frames.Count;
                for (int index = 0; index < frames.Count; index++)
                {
                    // ICO encodes a 256-pixel dimension as zero.
                    var dimension = (byte)(Sizes[index] % 256);
                    output.Write(dimension);
                    output.Write(dimension);
                    output.Write((ushort)0);
                    output.Write((ushort)1);
                    output.Write((ushort)32);
                    output.Write(frames[index].Length);
                    output.Write(offset);
                    offset += frames[index].Length;
                }
                foreach (var frame in frames)
                    output.Write(frame);
            }
        }

        private static Bitmap ReadImage(string path)
        {
            if (!String.Equals(Path.GetExtension(path), ".ico", StringComparison.OrdinalIgnoreCase))
                return new Bitmap(path);

            var handle = LoadImage(IntPtr.Zero, path, 1, 256, 256, 0x0010); // IMAGE_ICON, LR_LOADFROMFILE
            if (handle == IntPtr.Zero)
                throw new IOException("无法读取这张 ICO 图标，请选择另一张图片。");
            return ShortcutIcon.ReadHandle(handle);
        }

        private static void WriteBitmapFrame(Bitmap image, Stream output)
        {
            int size = image.Width;
            int maskStride = ((size + 31) / 32) * 4;
            var mask = new byte[size * maskStride];
            using (var frame = new BinaryWriter(output, System.Text.Encoding.UTF8, true))
            {
                frame.Write(40); // BITMAPINFOHEADER
                frame.Write(size);
                frame.Write(size * 2); // Color bitmap and AND mask.
                frame.Write((ushort)1);
                frame.Write((ushort)32);
                frame.Write(0); // BI_RGB
                frame.Write(size * size * 4);
                frame.Write(new byte[16]);

                for (int row = 0; row < size; row++)
                {
                    for (int x = 0; x < size; x++)
                    {
                        var pixel = image.GetPixel(x, size - 1 - row);
                        frame.Write((uint)pixel.ToArgb());
                        if (pixel.A == 0)
                            mask[row * maskStride + x / 8] |= (byte)(0x80 >> (x % 8));
                    }
                }
                frame.Write(mask);
            }
        }

        private static Rectangle FindArtwork(Bitmap image)
        {
            var canvas = new Rectangle(Point.Empty, image.Size);
            if (image.RawFormat.Equals(ImageFormat.Jpeg))
                return CenterSquare(canvas);

            int left = canvas.Width, top = canvas.Height, right = -1, bottom = -1;
            var hasTransparency = false;
            var pixels = image.LockBits(canvas, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                var row = new byte[canvas.Width * 4];
                for (int y = 0; y < canvas.Height; y++)
                {
                    Marshal.Copy(IntPtr.Add(pixels.Scan0, y * pixels.Stride), row, 0, row.Length);
                    for (int x = 0; x < canvas.Width; x++)
                    {
                        var alpha = row[x * 4 + 3];
                        hasTransparency |= alpha < 255;
                        if (alpha == 0)
                            continue;
                        left = Math.Min(left, x);
                        right = Math.Max(right, x);
                        top = Math.Min(top, y);
                        bottom = y;
                    }
                }
            }
            finally { image.UnlockBits(pixels); }

            if (right < 0)
                throw new IOException("这张图片完全透明，请选择一张有可见内容的图片。");
            return hasTransparency ? Rectangle.FromLTRB(left, top, right + 1, bottom + 1) : CenterSquare(canvas);
        }

        private static Rectangle CenterSquare(Rectangle canvas)
        {
            var length = Math.Min(canvas.Width, canvas.Height);
            return new Rectangle((canvas.Width - length) / 2, (canvas.Height - length) / 2, length, length);
        }

        private static Bitmap RenderFrame(Bitmap image, Rectangle artwork, int size)
        {
            var output = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            var padding = Math.Max(1, (int)Math.Round(size * 0.05));
            var scale = (double)(size - 2 * padding) / Math.Max(artwork.Width, artwork.Height);
            var width = Math.Max(1, (int)Math.Round(artwork.Width * scale));
            var height = Math.Max(1, (int)Math.Round(artwork.Height * scale));
            var target = new Rectangle((size - width) / 2, (size - height) / 2, width, height);
            using (var drawing = Graphics.FromImage(output))
            using (var attributes = new ImageAttributes())
            {
                drawing.InterpolationMode = InterpolationMode.HighQualityBicubic;
                drawing.PixelOffsetMode = PixelOffsetMode.HighQuality;
                attributes.SetWrapMode(WrapMode.TileFlipXY);
                drawing.DrawImage(image, target, artwork.X, artwork.Y, artwork.Width, artwork.Height,
                    GraphicsUnit.Pixel, attributes);
            }
            return output;
        }
    }

    internal sealed class ShortcutPanel : Form
    {
        private readonly ToolTip tooltips = new ToolTip();
        private readonly List<Image> icons = new List<Image>();
        private readonly Timer animation = new Timer { Interval = 16 };
        private readonly Timer refresh = new Timer { Interval = 110 };
        private readonly Stopwatch animationTime = new Stopwatch();
        private readonly string root;
        private readonly string desktop;
        private readonly string group;
        private readonly Point anchor;
        private readonly Panel viewport;
        private readonly Label statusLabel;
        private readonly bool dark;
        private readonly bool highContrast;
        private readonly bool openedAfterDrop;
        private FileSystemWatcher watcher;
        private TableLayoutPanel grid;
        private string[] displayed = new string[0];
        private string status = "拖入快捷方式";
        private ShortcutDropResult pendingDrop;
        private ShortcutContextMenu activeMenu;
        private bool launching;
        private bool dragging;
        private bool usingContextMenu;
        private bool closing;

        internal ShortcutPanel(string root, string desktop, string group, ShortcutDropResult drop = null, Point? origin = null)
        {
            this.root = root;
            this.desktop = desktop;
            this.group = group;
            anchor = origin ?? Cursor.Position;
            openedAfterDrop = drop != null;
            Text = "桌面分组";
            AccessibleName = "桌面快捷方式面板";
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Microsoft YaHei UI", 9F);
            KeyPreview = true;

            highContrast = SystemInformation.HighContrast;
            dark = !highContrast && Equals(Registry.GetValue(
                @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
                "AppsUseLightTheme", 1), 0);
            BackColor = highContrast ? SystemColors.Window :
                (dark ? Color.FromArgb(36, 43, 54) : Color.FromArgb(247, 250, 253));
            ForeColor = highContrast ? SystemColors.WindowText :
                (dark ? Color.FromArgb(239, 245, 254) : Color.FromArgb(27, 41, 57));
            Padding = new Padding(9);

            viewport = new Panel { Dock = DockStyle.Fill };
            var header = new Panel { Dock = DockStyle.Top, Height = 30 };
            statusLabel = new Label {
                Text = status, AutoEllipsis = true, Dock = DockStyle.Fill,
                Padding = new Padding(5, 0, 4, 0), TextAlign = ContentAlignment.MiddleLeft
            };
            var close = new Button {
                Text = "×", AccessibleName = "关闭分组", Dock = DockStyle.Right,
                Width = 30, FlatStyle = FlatStyle.Flat, TabStop = false
            };
            close.FlatAppearance.BorderSize = 0;
            close.Click += delegate { Close(); };
            header.Controls.Add(statusLabel);
            header.Controls.Add(close);
            Controls.Add(viewport);
            Controls.Add(header);
            RegisterDropTarget(this);
            RegisterDropTarget(viewport);
            RegisterDropTarget(header);
            RegisterDropTarget(statusLabel);

            var paths = Installation.ReadGroup(group);
            UpdateTiles(paths, drop == null ? new string[0] : drop.Paths, drop == null ? status : drop.Message);
            refresh.Tick += RefreshTiles;
            animation.Tick += FadeIn;
        }

        private void UpdateTiles(string[] paths, string[] highlighted, string message)
        {
            var lastScroll = -viewport.AutoScrollPosition.Y;
            var area = Screen.FromPoint(Visible ? Location : anchor).WorkingArea;
            ShortcutTile firstHighlighted = null;
            SuspendLayout();
            try
            {
                if (grid != null)
                {
                    viewport.Controls.Remove(grid);
                    grid.Dispose();
                    tooltips.RemoveAll();
                    foreach (var image in icons)
                        image.Dispose();
                    icons.Clear();
                }

                const int tileWidth = 113;
                const int tileHeight = 88;
                const int headerHeight = 30;
                var scrollbar = SystemInformation.VerticalScrollBarWidth;
                var maxColumns = Math.Max(1, (area.Width - Padding.Horizontal - scrollbar) / tileWidth);
                var itemCount = Math.Max(1, paths.Length);
                var columns = Math.Min(itemCount, Math.Min(3, maxColumns));
                var rows = (itemCount + columns - 1) / columns;
                var maxRows = Math.Max(1, (area.Height - Padding.Vertical - headerHeight - 32) / tileHeight);
                var visibleRows = Math.Min(rows, Math.Min(4, maxRows));
                var scrollWidth = rows > visibleRows ? scrollbar : 0;
                var gridWidth = columns * tileWidth + Padding.Horizontal + scrollWidth;
                ClientSize = new Size(Math.Max(gridWidth, 246), visibleRows * tileHeight + Padding.Vertical + headerHeight);

                viewport.AutoScroll = rows > visibleRows;
                viewport.AutoScrollMinSize = viewport.AutoScroll ? new Size(0, rows * tileHeight) : Size.Empty;
                grid = new TableLayoutPanel {
                    ColumnCount = columns, RowCount = rows, Dock = DockStyle.Top,
                    Height = rows * tileHeight, Margin = Padding.Empty
                };
                RegisterDropTarget(grid);
                var columnStyle = 100F / columns;
                for (int column = 0; column < columns; column++)
                    grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, columnStyle));
                for (int row = 0; row < rows; row++)
                    grid.RowStyles.Add(new RowStyle(SizeType.Absolute, tileHeight));
                viewport.Controls.Add(grid);

                if (paths.Length == 0)
                {
                    var empty = new Label {
                        Text = "分组为空，可将快捷方式拖到这里", TextAlign = ContentAlignment.MiddleCenter, Dock = DockStyle.Fill
                    };
                    RegisterDropTarget(empty);
                    grid.Controls.Add(empty, 0, 0);
                }

                for (int index = 0; index < paths.Length; index++)
                {
                    var path = paths[index];
                    var name = Path.GetFileNameWithoutExtension(path);
                    var image = ShortcutIcon.Read(path);
                    icons.Add(image);
                    var button = new ShortcutTile(delegate { DragShortcut(path); }, point => ShowShortcutMenu(path, point)) {
                        Text = name, AccessibleName = name, AutoEllipsis = true, Dock = DockStyle.Fill,
                        Font = Font, Margin = new Padding(2), Image = image,
                        TextImageRelation = TextImageRelation.ImageAboveText, UseVisualStyleBackColor = false
                    };
                    if (!highContrast)
                    {
                        button.FlatStyle = FlatStyle.Flat;
                        button.FlatAppearance.BorderColor = dark ? Color.FromArgb(77, 90, 108) : Color.FromArgb(210, 222, 236);
                        button.FlatAppearance.MouseOverBackColor = dark ? Color.FromArgb(58, 76, 99) : Color.FromArgb(224, 237, 252);
                        button.BackColor = dark ? Color.FromArgb(46, 56, 71) : Color.White;
                        button.ForeColor = ForeColor;
                    }
                    if (highlighted.Contains(path, StringComparer.OrdinalIgnoreCase))
                    {
                        button.BackColor = highContrast ? SystemColors.Highlight :
                            (dark ? Color.FromArgb(51, 78, 108) : Color.FromArgb(218, 236, 255));
                        if (highContrast)
                            button.ForeColor = SystemColors.HighlightText;
                        if (firstHighlighted == null)
                            firstHighlighted = button;
                    }
                    button.Click += delegate { Launch(path); };
                    tooltips.SetToolTip(button, name);
                    RegisterDropTarget(button);
                    grid.Controls.Add(button, index % columns, index / columns);
                }

                displayed = paths;
                status = message;
                statusLabel.Text = status;
            }
            finally { ResumeLayout(true); }

            if (viewport.AutoScroll)
            {
                viewport.AutoScrollPosition = new Point(0, lastScroll);
                if (firstHighlighted != null)
                    viewport.ScrollControlIntoView(firstHighlighted);
            }
            if (Visible)
                Location = ConstrainToScreen(Location, area);
        }

        private void RegisterDropTarget(Control target)
        {
            target.AllowDrop = true;
            target.DragEnter += PreviewIncomingDrop;
            target.DragOver += PreviewIncomingDrop;
            target.DragLeave += delegate { statusLabel.Text = status; };
            target.DragDrop += DropIntoPanel;
        }

        private void PreviewIncomingDrop(object sender, DragEventArgs args)
        {
            var canAdd = ShortcutDrag.ReadDroppedPaths(args).Any(Installation.IsShortcut);
            args.Effect = canAdd ? DragDropEffects.Copy : DragDropEffects.None;
            statusLabel.Text = canAdd ? "松开以添加快捷方式" : status;
        }

        private void DropIntoPanel(object sender, DragEventArgs args)
        {
            var files = ShortcutDrag.ReadDroppedPaths(args).Where(Installation.IsShortcut).ToArray();
            args.Effect = DragDropEffects.None;
            statusLabel.Text = status;
            if (files.Length == 0)
                return;

            try
            {
                pendingDrop = Installation.DropIntoGroup(root, desktop, group, files);
                args.Effect = DragDropEffects.Copy;
                ScheduleRefresh();
            }
            catch (Exception error)
            {
                MessageBox.Show(this, error.Message, "无法拖入快捷方式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ScheduleRefresh()
        {
            if (closing)
                return;
            refresh.Stop();
            refresh.Start();
        }

        private void RefreshTiles(object sender, EventArgs args)
        {
            if (usingContextMenu || dragging || launching)
                return;
            refresh.Stop();

            string[] paths;
            try { paths = Installation.ReadGroup(group); }
            catch (IOException) { statusLabel.Text = "暂时无法读取分组"; return; }
            catch (UnauthorizedAccessException) { statusLabel.Text = "无法读取分组"; return; }

            var receipt = pendingDrop;
            pendingDrop = null;
            if (receipt != null)
            {
                UpdateTiles(paths, receipt.Paths, receipt.Message);
            }
            else if (!paths.SequenceEqual(displayed, StringComparer.Ordinal))
            {
                var added = paths.Except(displayed, StringComparer.OrdinalIgnoreCase).ToArray();
                var removed = displayed.Except(paths, StringComparer.OrdinalIgnoreCase).ToArray();
                var message = "分组已更新";
                if (removed.Length == 0 && added.Length > 0)
                    message = added.Length == 1 ? "已添加「" + Path.GetFileNameWithoutExtension(added[0]) + "」" :
                        "已添加 " + added.Length + " 个快捷方式";
                else if (added.Length == 0 && removed.Length > 0)
                    message = removed.Length == 1 ? "已移除「" + Path.GetFileNameWithoutExtension(removed[0]) + "」" :
                        "已移除 " + removed.Length + " 个快捷方式";
                UpdateTiles(paths, added, message);
            }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var parameters = base.CreateParams;
                parameters.ClassStyle |= 0x00020000; // CS_DROPSHADOW
                return parameters;
            }
        }

        protected override void OnLoad(EventArgs args)
        {
            base.OnLoad(args);
            var mouse = anchor;
            var area = Screen.FromPoint(mouse).WorkingArea;
            var y = mouse.Y + 15 + Height <= area.Bottom ? mouse.Y + 15 : mouse.Y - Height - 12;
            Location = ConstrainToScreen(new Point(mouse.X - 18, y), area);

            if (!openedAfterDrop && SystemInformation.IsMenuAnimationEnabled && !highContrast)
                Opacity = .70;
        }

        private Point ConstrainToScreen(Point position, Rectangle area)
        {
            return new Point(Math.Max(area.Left, Math.Min(position.X, area.Right - Width)),
                Math.Max(area.Top, Math.Min(position.Y, area.Bottom - Height)));
        }

        protected override void OnSizeChanged(EventArgs args)
        {
            base.OnSizeChanged(args);
            var diameter = Math.Min(20, Math.Min(Width, Height));
            if (diameter == 0)
                return;

            using (var outline = new GraphicsPath())
            {
                outline.AddArc(0, 0, diameter, diameter, 180, 90);
                outline.AddArc(Width - diameter, 0, diameter, diameter, 270, 90);
                outline.AddArc(Width - diameter, Height - diameter, diameter, diameter, 0, 90);
                outline.AddArc(0, Height - diameter, diameter, diameter, 90, 90);
                outline.CloseFigure();
                var oldRegion = Region;
                Region = new Region(outline);
                if (oldRegion != null)
                    oldRegion.Dispose();
            }
        }

        protected override void OnShown(EventArgs args)
        {
            base.OnShown(args);
            watcher = new FileSystemWatcher(group) {
                IncludeSubdirectories = true, NotifyFilter = NotifyFilters.FileName | NotifyFilters.DirectoryName,
                SynchronizingObject = this
            };
            watcher.Created += delegate { ScheduleRefresh(); };
            watcher.Deleted += delegate { ScheduleRefresh(); };
            watcher.Renamed += delegate { ScheduleRefresh(); };
            watcher.Error += delegate { ScheduleRefresh(); };
            watcher.EnableRaisingEvents = true;
            ScheduleRefresh();
            if (!openedAfterDrop && Opacity < 1)
            {
                animationTime.Start();
                animation.Start();
            }
        }

        protected override void WndProc(ref Message message)
        {
            if (activeMenu == null || !activeMenu.Forward(ref message))
                base.WndProc(ref message);
        }

        protected override bool ProcessCmdKey(ref Message message, Keys key)
        {
            if (key == Keys.Escape)
            {
                Close();
                return true;
            }
            return base.ProcessCmdKey(ref message, key);
        }

        private void FadeIn(object sender, EventArgs args)
        {
            var progress = Math.Min(1, animationTime.Elapsed.TotalMilliseconds / 170);
            Opacity = .70 + .30 * progress;
            if (progress >= 1)
                animation.Stop();
        }

        private void ShowShortcutMenu(string path, Point point)
        {
            if (launching || dragging || usingContextMenu)
                return;

            var launch = false;
            var refreshAfterMenu = false;
            usingContextMenu = true;
            try
            {
                using (var menu = new ShortcutContextMenu(path, Handle, (ModifierKeys & Keys.Shift) == Keys.Shift))
                {
                    activeMenu = menu;
                    var command = menu.Show(point);
                    activeMenu = null;
                    if (command != 0)
                    {
                        var verb = menu.Verb(command);
                        launch = String.Equals(verb, "open", StringComparison.OrdinalIgnoreCase);
                        if (String.Equals(verb, "rename", StringComparison.OrdinalIgnoreCase))
                            refreshAfterMenu = RenameShortcut(path);
                        else if (!launch)
                        {
                            menu.Invoke(command, point);
                            if (String.Equals(verb, "copy", StringComparison.OrdinalIgnoreCase) ||
                                String.Equals(verb, "cut", StringComparison.OrdinalIgnoreCase))
                                ShortcutContextMenu.OleFlushClipboard();
                            refreshAfterMenu = true;
                        }
                    }
                }
            }
            catch (Exception error)
            {
                MessageBox.Show(this, error.Message, "快捷方式菜单", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                activeMenu = null;
                usingContextMenu = false;
            }

            if (launch)
                Launch(path);
            else if (refreshAfterMenu)
                ScheduleRefresh();
        }

        private bool RenameShortcut(string path)
        {
            var name = Path.GetFileNameWithoutExtension(path);
            using (var dialog = new Form {
                Text = "重命名快捷方式", Font = Font, ClientSize = new Size(360, 103),
                StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog,
                ShowInTaskbar = false, MinimizeBox = false, MaximizeBox = false
            })
            {
                var input = new TextBox { Text = name, Location = new Point(14, 16), Width = 332 };
                var save = new Button {
                    Text = "确定", DialogResult = DialogResult.OK, Location = new Point(183, 56), Size = new Size(77, 30)
                };
                var cancel = new Button {
                    Text = "取消", DialogResult = DialogResult.Cancel, Location = new Point(269, 56), Size = new Size(77, 30)
                };
                dialog.Controls.Add(input);
                dialog.Controls.Add(save);
                dialog.Controls.Add(cancel);
                dialog.AcceptButton = save;
                dialog.CancelButton = cancel;
                input.SelectAll();
                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return false;

                var newName = input.Text.Trim();
                if (String.Equals(newName, name, StringComparison.Ordinal))
                    return false;
                if (newName.Length == 0 || newName.EndsWith(".", StringComparison.Ordinal) ||
                    newName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                    throw new IOException("请输入可以用于 Windows 文件名的名称。");
                var destination = Path.Combine(Path.GetDirectoryName(path), newName + Path.GetExtension(path));
                File.Move(path, destination);
                return true;
            }
        }

        private void DragShortcut(string path)
        {
            if (launching || usingContextMenu || dragging)
                return;

            dragging = true;
            try
            {
                if (ShortcutDrag.MoveOut(path, Handle))
                    ScheduleRefresh();
            }
            catch (Exception error)
            {
                MessageBox.Show(this, error.Message, "无法拖出快捷方式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally { dragging = false; }
        }

        private void Launch(string path)
        {
            if (launching)
                return;

            launching = true;
            try
            {
                DesktopShell.LaunchShortcut(path, Handle);
                Close();
            }
            catch (Exception error)
            {
                var windowsError = error as Win32Exception;
                if (windowsError == null || windowsError.NativeErrorCode != 1223)
                {
                    var name = Path.GetFileNameWithoutExtension(path);
                    MessageBox.Show(this, "无法启动「" + name + "」。\r\n\r\n" + error.Message,
                        "未能打开快捷方式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            finally { launching = false; }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && !closing)
            {
                closing = true;
                if (watcher != null)
                    watcher.Dispose();
                animation.Dispose();
                refresh.Dispose();
                tooltips.Dispose();
                foreach (var icon in icons)
                    icon.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    internal sealed class ShortcutTile : Button
    {
        private readonly Action drag;
        private readonly Action<Point> showMenu;
        private Rectangle dragThreshold;
        private bool leftPressed;
        private bool dragged;

        internal ShortcutTile(Action drag, Action<Point> showMenu)
        {
            this.drag = drag;
            this.showMenu = showMenu;
        }

        protected override void OnMouseDown(MouseEventArgs args)
        {
            if (args.Button == MouseButtons.Left)
            {
                var size = SystemInformation.DragSize;
                dragThreshold = new Rectangle(args.X - size.Width / 2, args.Y - size.Height / 2, size.Width, size.Height);
                leftPressed = true;
                dragged = false;
            }
            base.OnMouseDown(args);
        }

        protected override void OnMouseMove(MouseEventArgs args)
        {
            base.OnMouseMove(args);
            if (leftPressed && args.Button == MouseButtons.Left && !dragThreshold.Contains(args.Location))
            {
                leftPressed = false;
                dragged = true;
                Capture = false;
                drag();
            }
        }

        protected override void OnMouseUp(MouseEventArgs args)
        {
            leftPressed = false;
            base.OnMouseUp(args);
            if (args.Button == MouseButtons.Right && ClientRectangle.Contains(args.Location))
                showMenu(PointToScreen(args.Location));
        }

        protected override void OnClick(EventArgs args)
        {
            if (!dragged)
                base.OnClick(args);
        }

        protected override void OnKeyDown(KeyEventArgs args)
        {
            dragged = false;
            base.OnKeyDown(args);
        }

        protected override bool ProcessCmdKey(ref Message message, Keys keys)
        {
            if (keys == Keys.Apps || keys == (Keys.Shift | Keys.F10))
            {
                showMenu(PointToScreen(new Point(8, Height)));
                return true;
            }
            return base.ProcessCmdKey(ref message, keys);
        }
    }

    internal static class ShortcutIcon
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct FileInfo
        {
            internal IntPtr Icon;
            internal int IconIndex;
            internal uint Attributes;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] internal string DisplayName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)] internal string TypeName;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SHGetFileInfo(string path, uint attributes, out FileInfo info, uint size, uint flags);

        [DllImport("user32.dll")]
        private static extern bool DestroyIcon(IntPtr icon);

        internal static Bitmap Read(string path)
        {
            FileInfo info;
            SHGetFileInfo(path, 0, out info, (uint)Marshal.SizeOf(typeof(FileInfo)), 0x00000100); // SHGFI_ICON
            if (info.Icon == IntPtr.Zero)
                return SystemIcons.Application.ToBitmap();

            return ReadHandle(info.Icon);
        }

        internal static Bitmap ReadHandle(IntPtr handle)
        {
            try
            {
                using (var icon = Icon.FromHandle(handle))
                    return icon.ToBitmap();
            }
            finally { DestroyIcon(handle); }
        }
    }
}
