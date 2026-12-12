using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Windows.Forms;
using Ookii.Dialogs.WinForms;

namespace UnblockFilePreview
{
    public class MainForm : Form
    {
        private TextBox txtFolder = null!;
        private Button btnSelectFolder = null!;

        private CheckBox chkRecurse = null!;
        private CheckBox chkOfficeDocs = null!;
        private CheckBox chkSourceCode = null!;

        private CheckedListBox clbExts = null!;
        private Button btnScan = null!;
        private Button btnDryRun = null!;
        private Button btnUnblockSelected = null!;

        private Label lblFiles = null!;
        private ListView lvFiles = null!;
        private TextBox txtLog = null!;
        private bool updatingFileList;

        private readonly ToolTip toolTip = new ToolTip();

        // Base allowlist: common preview-friendly formats; Office extensions are added separately.
        private readonly string[] defaultExtAllowlist = new[]
        {
            ".pdf", ".txt", ".md", ".csv", ".tsv", ".json", ".xml", ".log",
            ".html", ".rtf", ".yaml", ".yml",
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff",
            ".svg", ".webp", ".heic"
        };

        private static readonly string[] officeExts = new[] { 
            ".doc", ".docx", ".docm",  // Word
            ".xls", ".xlsx", ".xlsm", ".xlsb",  // Excel
            ".ppt", ".pptx", ".pptm"   // PowerPoint
        };

        // Source-code formats are opt-in because removing MOTW from executable scripts
        // has a higher security impact than unblocking ordinary preview files.
        private static readonly string[] sourceCodeExts = new[]
        {
            ".py", ".pyw", ".pyi", ".ipynb",   // Python / Jupyter
            ".r", ".rmd", ".qmd",              // R, R Markdown, Quarto
            ".sh", ".bash", ".zsh", ".fish",  // Unix shells
            ".ksh", ".csh", ".tcsh", ".command",
            ".ps1", ".psm1", ".psd1",          // PowerShell
            ".bat", ".cmd",                     // Windows command scripts
            ".js", ".mjs", ".cjs", ".jsx",    // JavaScript / TypeScript
            ".ts", ".tsx",
            ".cc", ".cpp",                      // C++
            ".rs",                               // Rust
            ".m", ".mlx",                       // MATLAB
            ".rb", ".pl", ".php", ".lua", ".jl"
        };

        // Layout constants (easy to tweak)
        private const int MarginX = 12;
        private const int TopY = 12;

        private const int LeftColWidth = 240;   // allowlist column
        private const int Gap = 18;             // space between columns
        private const int RightColWidth = 780;  // file list column (will be set by form width)
        private const int RowH = 30;

        public MainForm()
        {
            try
            {
                var v = Application.ProductVersion ?? "?";
                Text = $"Unblock File Preview ({v})";
            }
            catch { Text = "Unblock File Preview"; }

            try
            {
                var assembly = Assembly.GetExecutingAssembly();
                var resourceName = "UnblockFilePreview.assets.UnblockFilePreview.ico";
                using var stream = assembly.GetManifestResourceStream(resourceName);
                if (stream != null)
                {
                    Icon = new Icon(stream);
                }
                else
                {
                    Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                }
            }
            catch { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            
            Width = 1060;
            Height = 740;
            
            BuildUi();
        }

        private void BuildUi()
        {
            // ---- Row 1: folder selector (taller textbox) ----
            var lblFolder = new Label { Left = MarginX, Top = TopY + 6, Width = 60, Text = "Folder:" };

            txtFolder = new TextBox
            {
                Left = MarginX + 65,
                Top = TopY,
                Width = 770,
                Multiline = true,
                Height = 30,
                ReadOnly = true,
                ScrollBars = ScrollBars.Horizontal
            };

            btnSelectFolder = new Button
            {
                Left = MarginX + 65 + 770 + 15,
                Top = TopY,
                Width = 170,
                Height = 30,
                Text = "Select folder..."
            };
            btnSelectFolder.Click += (_, __) => SelectFolder();

            // ---- Row 2: options ----
            int optionsTop = TopY + 40;
            var includeOptions = new FlowLayoutPanel
            {
                Left = MarginX,
                Top = optionsTop,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            var lblInclude = new Label
            {
                Width = 65,
                Height = 24,
                Text = "Include:",
                TextAlign = ContentAlignment.MiddleLeft,
                Margin = new Padding(0, 2, 0, 0)
            };
            chkRecurse = new CheckBox
            {
                AutoSize = true,
                Text = "subfolders",
                Checked = true,
                Margin = new Padding(0, 3, 18, 0)
            };

            chkOfficeDocs = new CheckBox
            {
                AutoSize = true,
                Text = "Office documents (Word/Excel/PowerPoint)",
                Checked = true,
                Margin = new Padding(0, 3, 18, 0)
            };
            toolTip.SetToolTip(chkOfficeDocs,
                "Adds Office document extensions (.doc/.docx, .xls/.xlsx, .ppt/.pptx, etc.) to the allowed list.\r\n" +
                "Only enable this if you trust the file source.");
            chkOfficeDocs.CheckedChanged += (_, __) => SyncOfficeExtensionsToAllowedList();

            chkSourceCode = new CheckBox
            {
                AutoSize = true,
                Text = "code scripts",
                Checked = false,
                Margin = new Padding(0, 3, 0, 0)
            };
            toolTip.SetToolTip(chkSourceCode,
                "Adds Python, R, MATLAB, C++, Rust, shell, Quarto, PowerShell, JavaScript and other source extensions.\r\n" +
                "Only enable this if you trust the file source; unblocked scripts may be executable.");
            chkSourceCode.CheckedChanged += (_, __) => SyncSourceCodeExtensionsToAllowedList();

            includeOptions.Controls.AddRange(new Control[] { lblInclude, chkRecurse, chkOfficeDocs, chkSourceCode });

            // ---- Two-column area ----
            // Left: allowlist + buttons underneath
            int twoColTop = optionsTop + 40;

            var lblExt = new Label
            {
                Left = MarginX,
                Top = twoColTop,
                Width = LeftColWidth,
                Text = "Allowed extensions:"
            };

            int clbTop = twoColTop + 24;
            int clbHeight = 380; // taller allowlist window
            clbExts = new CheckedListBox
            {
                Left = MarginX,
                Top = clbTop,
                Width = LeftColWidth,
                Height = clbHeight,
                CheckOnClick = true
            };

            foreach (var ext in defaultExtAllowlist.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(x => x))
                clbExts.Items.Add(ext, true);

            SyncOfficeExtensionsToAllowedList();

            toolTip.SetToolTip(clbExts, "Only blocked files with these extensions will be listed/unblocked.");

            // Buttons below extension window
            int btnTop = clbTop + clbHeight + 12;
            btnScan = new Button
            {
                Left = MarginX,
                Top = btnTop,
                Width = LeftColWidth,
                Height = 34,
                Text = "Scan (blocked only)"
            };
            btnScan.Click += async (_, __) => await ScanAsync();

            btnDryRun = new Button
            {
                Left = MarginX,
                Top = btnTop + 44,
                Width = LeftColWidth,
                Height = 34,
                Text = "Dry run",
                Enabled = false
            };
            btnDryRun.Click += async (_, __) => await DryRunSelectedAsync();

            btnUnblockSelected = new Button
            {
                Left = MarginX,
                Top = btnTop + 88,
                Width = LeftColWidth,
                Height = 34,
                Text = "Unblock selected",
                Enabled = false
            };
            btnUnblockSelected.Click += async (_, __) => await UnblockSelectedAsync();

            toolTip.SetToolTip(btnScan, "Find files that still have Mark of the Web (Zone.Identifier).");
            toolTip.SetToolTip(btnDryRun, "Preview what would be unblocked without making changes.");
            toolTip.SetToolTip(btnUnblockSelected, "Remove Mark of the Web for the checked files.");

            // Right: file list aligned to top of allowlist (top aligns with clbExts top)
            int rightLeft = MarginX + LeftColWidth + Gap;
            int rightWidth = ClientSize.Width - rightLeft - MarginX; // respect current window width
            
            lblFiles = new Label
            {
                Left = rightLeft,
                Top = twoColTop,
                Width = rightWidth,
                Text = "Blocked files:"
            };
            
            int lvTop = clbTop; // ALIGN TOP with allowlist listbox
            int lvHeight = (btnTop + 88 + 34) - lvTop; // roughly align bottom with buttons area
            // But we also want it to feel big, so give it a minimum height and let log take the rest.
            lvHeight = Math.Max(lvHeight, 430);

            lvFiles = new ListView
            {
                Left = rightLeft,
                Top = lvTop,
                Width = rightWidth,
                Height = lvHeight,
                View = View.Details,
                CheckBoxes = true,
                FullRowSelect = true
            };
            lvFiles.Columns.Add("File", 500);
            lvFiles.Columns.Add("Ext", 70);
            lvFiles.Columns.Add("Size", 90);
            lvFiles.Columns.Add("Last Modified", 160);

            lvFiles.ItemChecked += (_, __) =>
            {
                if (updatingFileList) return;

                bool hasSelection = lvFiles.CheckedItems.Count > 0;
                btnDryRun.Enabled = hasSelection;
                btnUnblockSelected.Enabled = hasSelection;
            };

            // Log at bottom, spanning full width
            int logTop = lvFiles.Bottom + 12;
            int logHeight = ClientSize.Height - logTop - 12;
            logHeight = Math.Max(logHeight, 90);

            txtLog = new TextBox
            {
                Left = MarginX,
                Top = logTop,
                Width = ClientSize.Width - 2 * MarginX,
                Height = logHeight,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                ReadOnly = true
            };

            // Handle resizing so right column & log expand nicely
            Resize += (_, __) => ReflowLayout();

            Controls.Add(lblFolder);
            Controls.Add(txtFolder);
            Controls.Add(btnSelectFolder);

            Controls.Add(includeOptions);

            Controls.Add(lblExt);
            Controls.Add(clbExts);
            Controls.Add(btnScan);
            Controls.Add(btnDryRun);
            Controls.Add(btnUnblockSelected);

            Controls.Add(lblFiles);
            Controls.Add(lvFiles);
            Controls.Add(txtLog);

            // Initial layout reflow for correct widths/heights
            ReflowLayout();
        }

        private void ReflowLayout()
        {
            // Keep right side list and log responsive on resize
            int rightLeft = MarginX + LeftColWidth + Gap;
            int rightWidth = ClientSize.Width - rightLeft - MarginX;
            if (rightWidth < 300) rightWidth = 300;

            lblFiles.Left = rightLeft;
            lblFiles.Width = rightWidth;
            
            lvFiles.Left = rightLeft;
            lvFiles.Width = rightWidth;

            // Make lvFiles height take most vertical space, keeping log visible
            int logMinHeight = 90;
            int spacing = 12;

            // lvFiles top is aligned with clbExts top; keep that
            int lvTop = lvFiles.Top;
            int logTop = ClientSize.Height - logMinHeight - spacing;
            if (logTop < lvTop + 220) logTop = lvTop + 220;

            lvFiles.Height = Math.Max(260, logTop - spacing - lvTop);

            // Adjust extension list height so bottom of "Unblock selected" button aligns with bottom of right panel
            // Bottom of btnUnblockSelected = clbTop + clbHeight + 12 + 88 + 34 = clbTop + clbHeight + 134
            // Bottom of lvFiles = lvTop + lvHeight = clbTop + lvHeight (since lvTop = clbTop)
            // For alignment: clbHeight + 134 = lvHeight, so clbHeight = lvHeight - 134
            int desiredClbHeight = lvFiles.Height - 134;
            int minClbHeight = 200; // minimum reasonable height for the extension list
            clbExts.Height = Math.Max(minClbHeight, desiredClbHeight);
            
            // Update button positions based on new clbExts height
            int btnTop = clbExts.Top + clbExts.Height + 12;
            btnScan.Top = btnTop;
            btnDryRun.Top = btnTop + 44;
            btnUnblockSelected.Top = btnTop + 88;

            txtLog.Left = MarginX;
            txtLog.Width = ClientSize.Width - 2 * MarginX;
            txtLog.Top = lvFiles.Bottom + spacing;
            txtLog.Height = ClientSize.Height - txtLog.Top - spacing;
            if (txtLog.Height < logMinHeight) txtLog.Height = logMinHeight;

            // Resize folder row widgets to match width changes
            txtFolder.Width = Math.Max(400, ClientSize.Width - (MarginX + 65) - 170 - 15 - MarginX);
            btnSelectFolder.Left = txtFolder.Right + 15;

            // Keep options row from overflowing too badly (leave as-is; WinForms is limited)
        }

        private void Log(string msg)
        {
            txtLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {msg}{Environment.NewLine}");
        }

        private void SelectFolder()
        {
            var dlg = new VistaFolderBrowserDialog
            {
                Description = "Select a folder to enable Explorer preview (removes Mark of the Web for trusted files).",
                UseDescriptionForTitle = true,
                ShowNewFolderButton = false
            };

            if (!string.IsNullOrWhiteSpace(txtFolder.Text) && Directory.Exists(txtFolder.Text))
                dlg.SelectedPath = txtFolder.Text;

            if (dlg.ShowDialog(this) == DialogResult.OK)
            {
                txtFolder.Text = dlg.SelectedPath;
                Log($"Selected folder: {dlg.SelectedPath}");
            }
        }

        private string[] GetSelectedExtensions()
        {
            return clbExts.CheckedItems
                          .Cast<string>()
                          .Select(e => e.Trim().ToLowerInvariant())
                          .Where(e => e.StartsWith("."))
                          .Distinct()
                          .ToArray();
        }

        // Toggle: add/remove Office extensions in the allowlist UI (checked by default when added).
        private void SyncOfficeExtensionsToAllowedList()
        {
            SyncExtensionsToAllowedList(officeExts, chkOfficeDocs.Checked);
        }

        private void SyncSourceCodeExtensionsToAllowedList()
        {
            SyncExtensionsToAllowedList(sourceCodeExts, chkSourceCode.Checked);
        }

        private void SyncExtensionsToAllowedList(string[] extensions, bool include)
        {
            if (include)
            {
                foreach (var ext in extensions)
                {
                    int idx = IndexOfItem(clbExts, ext);
                    if (idx < 0)
                        clbExts.Items.Add(ext, true);
                    else
                        clbExts.SetItemChecked(idx, true);
                }
                SortCheckedListBoxItems(clbExts);
            }
            else
            {
                for (int i = clbExts.Items.Count - 1; i >= 0; i--)
                {
                    var item = (clbExts.Items[i]?.ToString() ?? "").Trim();
                    if (extensions.Contains(item, StringComparer.OrdinalIgnoreCase))
                        clbExts.Items.RemoveAt(i);
                }
            }
        }

        private static int IndexOfItem(CheckedListBox clb, string value)
        {
            for (int i = 0; i < clb.Items.Count; i++)
            {
                var item = clb.Items[i]?.ToString();
                if (string.Equals(item, value, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return -1;
        }

        private static void SortCheckedListBoxItems(CheckedListBox clb)
        {
            var items = new List<(string ext, bool isChecked)>();
            for (int i = 0; i < clb.Items.Count; i++)
            {
                string ext = (clb.Items[i]?.ToString() ?? "").Trim();
                bool isChecked = clb.GetItemChecked(i);
                if (!string.IsNullOrWhiteSpace(ext))
                    items.Add((ext, isChecked));
            }

            items = items.OrderBy(x => x.ext, StringComparer.OrdinalIgnoreCase).ToList();

            clb.Items.Clear();
            foreach (var (ext, isChecked) in items)
                clb.Items.Add(ext, isChecked);
        }

        // ---------------- PowerShell runner ----------------

        private async System.Threading.Tasks.Task<(int exitCode, string stdout, string stderr)> RunPowerShellAsync(string psScript)
        {
            string script = @"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
$ProgressPreference = 'SilentlyContinue'
" + psScript;
            string encodedScript = Convert.ToBase64String(Encoding.Unicode.GetBytes(script));

            var psi = new ProcessStartInfo
            {
                FileName = "powershell.exe",
                Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand " + encodedScript,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8
            };

            using var p = new Process { StartInfo = psi };
            p.Start();
            var stdoutTask = p.StandardOutput.ReadToEndAsync();
            var stderrTask = p.StandardError.ReadToEndAsync();
            await p.WaitForExitAsync();
            string stdout = await stdoutTask;
            string stderr = await stderrTask;
            return (p.ExitCode, stdout, stderr);
        }

        private static string PsSingleQuote(string s) => s.Replace("'", "''");

        // ---------------- Scan logic ----------------

        private async System.Threading.Tasks.Task ScanAsync()
        {
            var folder = txtFolder.Text.Trim();
            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
            {
                MessageBox.Show("Please select a valid folder first.", "No folder selected",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var exts = GetSelectedExtensions();
            if (exts.Length == 0)
            {
                MessageBox.Show("Please select at least one allowed extension.", "No extensions selected",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            btnScan.Enabled = false;
            btnDryRun.Enabled = false;
            btnUnblockSelected.Enabled = false;
            btnSelectFolder.Enabled = false;

            lvFiles.Items.Clear();
            Log("Scanning for blocked files (Mark of the Web / Zone.Identifier) ...");

            List<FileRow> rows;
            try
            {
                var recurse = chkRecurse.Checked;
                var progress = new Progress<int>(count =>
                {
                    Log($"Scanning... checked {count:N0} files");
                });

                rows = await System.Threading.Tasks.Task.Run(() => ScanBlockedFiles(folder, exts, recurse, progress));
            }
            catch (Exception ex)
            {
                Log("Scan failed: " + ex.Message);
                btnScan.Enabled = true;
                btnSelectFolder.Enabled = true;
                return;
            }

            if (rows.Count == 0)
            {
                Log("No blocked files found (within allowlist).");
                btnScan.Enabled = true;
                btnSelectFolder.Enabled = true;
                return;
            }

            var items = rows.OrderBy(r => r.FullName, StringComparer.OrdinalIgnoreCase)
                .Select(r =>
                {
                    var item = new ListViewItem(r.Name)
                    {
                        Tag = r.FullName,
                        Checked = true
                    };
                    item.SubItems.Add(r.Ext);
                    item.SubItems.Add(FormatBytes(r.Length));
                    item.SubItems.Add(r.LastWriteTimeStr);
                    return item;
                })
                .ToArray();

            updatingFileList = true;
            lvFiles.BeginUpdate();
            try
            {
                lvFiles.Items.AddRange(items);
            }
            finally
            {
                lvFiles.EndUpdate();
                updatingFileList = false;
            }

            Log($"Scan complete. Blocked files found: {rows.Count}");

            btnScan.Enabled = true;
            btnSelectFolder.Enabled = true;
            btnDryRun.Enabled = rows.Count > 0;
            btnUnblockSelected.Enabled = rows.Count > 0;
        }

        // ---------------- Unblock logic ----------------

        private async System.Threading.Tasks.Task UnblockSelectedAsync()
        {
            if (lvFiles.CheckedItems.Count == 0)
            {
                MessageBox.Show("Please select at least one file to unblock.", "No selection",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var res = MessageBox.Show(
                "This will remove 'downloaded from the Internet' mark (Mark of the Web) for the selected files.\n\nProceed only if you trust the source.",
                "Confirm unblock",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (res != DialogResult.Yes) return;

            btnUnblockSelected.Enabled = false;
            btnDryRun.Enabled = false;
            btnScan.Enabled = false;
            btnSelectFolder.Enabled = false;
            lvFiles.Enabled = false;

            var selectedItems = lvFiles.CheckedItems.Cast<ListViewItem>().ToArray();
            var paths = selectedItems.Select(i => (string)i.Tag!).ToArray();

            Log($"Unblocking {paths.Length} file(s) ...");

            string? pathsFile = null;
            try
            {
                pathsFile = Path.GetTempFileName();
                await File.WriteAllLinesAsync(pathsFile, paths, new UTF8Encoding(false));
                string psPathsFile = PsSingleQuote(pathsFile);

                string ps = $@"
$paths = Get-Content -LiteralPath '{psPathsFile}' -Encoding UTF8
$unblockedPaths = @(foreach ($p in $paths) {{
  try {{
    Unblock-File -LiteralPath $p -ErrorAction Stop
    ""$p""
  }} catch {{
    Write-Error ""Failed: $p -> $($_.Exception.Message)""
  }}
}})
ConvertTo-Json -InputObject $unblockedPaths -Compress
";

                var (code, stdout, stderr) = await RunPowerShellAsync(ps);

                if (!string.IsNullOrWhiteSpace(stderr))
                    Log("PS ERR: " + stderr.Trim());

                if (code != 0)
                    Log($"Unblock step failed. Exit code: {code}");

                var unblockedPaths = new HashSet<string>(
                    string.IsNullOrWhiteSpace(stdout)
                        ? Array.Empty<string>()
                        : JsonSerializer.Deserialize<string[]>(stdout) ?? Array.Empty<string>(),
                    StringComparer.OrdinalIgnoreCase);

                int unblockedCount = 0;
                updatingFileList = true;
                lvFiles.BeginUpdate();
                try
                {
                    foreach (var item in selectedItems)
                    {
                        if (unblockedPaths.Contains((string)item.Tag!))
                        {
                            lvFiles.Items.Remove(item);
                            unblockedCount++;
                        }
                    }
                }
                finally
                {
                    lvFiles.EndUpdate();
                    updatingFileList = false;
                }

                Log($"Unblock complete. Unblocked: {unblockedCount}; failed: {paths.Length - unblockedCount}.");
            }
            catch (Exception ex)
            {
                Log("Unblock failed: " + ex.Message);
            }
            finally
            {
                if (pathsFile != null)
                    TryDeleteFile(pathsFile);

                lvFiles.Enabled = true;
                btnScan.Enabled = true;
                btnSelectFolder.Enabled = true;
                bool hasSelection = lvFiles.CheckedItems.Count > 0;
                btnDryRun.Enabled = hasSelection;
                btnUnblockSelected.Enabled = hasSelection;
            }
        }

        private async System.Threading.Tasks.Task DryRunSelectedAsync()
        {
            if (lvFiles.CheckedItems.Count == 0)
            {
                MessageBox.Show("Please select at least one file for dry run.", "No selection",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            btnDryRun.Enabled = false;
            btnUnblockSelected.Enabled = false;
            btnScan.Enabled = false;
            btnSelectFolder.Enabled = false;

            var paths = lvFiles.CheckedItems.Cast<ListViewItem>()
                           .Select(i => (string)i.Tag!)
                           .ToArray();

            Log($"Dry run: {paths.Length} file(s) ...");

            var pathsFile = Path.GetTempFileName();
            await File.WriteAllLinesAsync(pathsFile, paths, new UTF8Encoding(false));
            string whatIf = " -WhatIf";
            string psPathsFile = PsSingleQuote(pathsFile);

            string ps = $@"
$paths = Get-Content -LiteralPath '{psPathsFile}' -Encoding UTF8
foreach ($p in $paths) {{
  try {{
    Unblock-File -LiteralPath $p -ErrorAction Stop{whatIf}
  }} catch {{
    Write-Error ""Failed: $p -> $($_.Exception.Message)""
  }}
}}
";

            (int code, string stderr) result;
            try
            {
                var (code, _, stderr) = await RunPowerShellAsync(ps);
                result = (code, stderr);
            }
            finally
            {
                TryDeleteFile(pathsFile);
            }

            if (!string.IsNullOrWhiteSpace(result.stderr))
                Log("PS ERR: " + result.stderr.Trim());

            if (result.code != 0)
            {
                Log($"Dry run step failed. Exit code: {result.code}");
            }
            else
            {
                Log("Dry run complete (no changes made).");
            }

            btnScan.Enabled = true;
            btnSelectFolder.Enabled = true;
            bool hasSelection = lvFiles.CheckedItems.Count > 0;
            btnDryRun.Enabled = hasSelection;
            btnUnblockSelected.Enabled = hasSelection;
        }

        // ---------------- Helpers ----------------

        private static string FormatBytes(long bytes)
        {
            string[] suffix = { "B", "KB", "MB", "GB", "TB" };
            double v = bytes;
            int i = 0;
            while (v >= 1024 && i < suffix.Length - 1) { v /= 1024; i++; }
            return $"{v:0.##} {suffix[i]}";
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                File.Delete(path);
            }
            catch
            {
                // Best-effort cleanup only.
            }
        }

        private static List<FileRow> ScanBlockedFiles(string folder, string[] exts, bool recurse, IProgress<int> progress)
        {
            var rows = new List<FileRow>();
            var allowedExts = new HashSet<string>(exts, StringComparer.OrdinalIgnoreCase);
            var scanned = 0;

            foreach (var path in EnumerateFilesSafe(folder, recurse))
            {
                scanned++;
                if (scanned % 1000 == 0)
                    progress.Report(scanned);

                FileInfo info;
                try
                {
                    info = new FileInfo(path);
                    if (!allowedExts.Contains(info.Extension))
                        continue;

                    if (!HasZoneIdentifier(path))
                        continue;
                }
                catch
                {
                    continue;
                }

                rows.Add(new FileRow
                {
                    FullName = info.FullName,
                    Name = info.Name,
                    Ext = info.Extension,
                    Length = info.Length,
                    LastWriteTimeStr = info.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")
                });
            }

            return rows;
        }

        private static IEnumerable<string> EnumerateFilesSafe(string folder, bool recurse)
        {
            if (!recurse)
            {
                string[] files;
                try
                {
                    files = Directory.GetFiles(folder);
                }
                catch
                {
                    yield break;
                }

                foreach (var file in files)
                    yield return file;

                yield break;
            }

            var pending = new Stack<string>();
            pending.Push(folder);

            while (pending.Count > 0)
            {
                var current = pending.Pop();

                string[] files;
                try
                {
                    files = Directory.GetFiles(current);
                }
                catch
                {
                    files = Array.Empty<string>();
                }

                foreach (var file in files)
                    yield return file;

                string[] dirs;
                try
                {
                    dirs = Directory.GetDirectories(current);
                }
                catch
                {
                    dirs = Array.Empty<string>();
                }

                foreach (var dir in dirs)
                    pending.Push(dir);
            }
        }

        private static bool HasZoneIdentifier(string path)
        {
            try
            {
                using var stream = new FileStream(path + ":Zone.Identifier", FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                return stream.Length >= 0;
            }
            catch
            {
                return false;
            }
        }

        private sealed class FileRow
        {
            public string FullName { get; set; } = "";
            public string Name { get; set; } = "";
            public string Ext { get; set; } = "";
            public long Length { get; set; }
            public string LastWriteTimeStr { get; set; } = "";
        }

        private static List<FileRow> ParseJsonRows(string json)
        {
            var rows = new List<FileRow>();
            using var doc = JsonDocument.Parse(json);

            if (doc.RootElement.ValueKind == JsonValueKind.Array)
            {
                foreach (var el in doc.RootElement.EnumerateArray())
                    rows.Add(ParseRow(el));
            }
            else if (doc.RootElement.ValueKind == JsonValueKind.Object)
            {
                rows.Add(ParseRow(doc.RootElement));
            }
            else
            {
                throw new InvalidOperationException("Unexpected JSON output from PowerShell scan.");
            }

            return rows;

            static FileRow ParseRow(JsonElement el)
            {
                return new FileRow
                {
                    FullName = el.GetProperty("FullName").GetString() ?? "",
                    Name = el.GetProperty("Name").GetString() ?? "",
                    Ext = el.GetProperty("Ext").GetString() ?? "",
                    Length = el.TryGetProperty("Length", out var len) ? len.GetInt64() : 0,
                    LastWriteTimeStr = el.TryGetProperty("LastWriteTimeStr", out var t)
                        ? (t.GetString() ?? "")
                        : ""
                };
            }
        }
    }
}
