using System;
using System.Diagnostics;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using Chexcel.UI;

namespace Chexcel.Setup
{
    /// <summary>The install wizard: Welcome → Installing → Finished, in Chexcel's teal style.</summary>
    internal sealed class WizardForm : Form
    {
        private static readonly Color Teal = Color.FromArgb(0x12, 0x6B, 0x6D);
        private static readonly Color TealMid = Color.FromArgb(0x2A, 0x8C, 0x8A);
        private static readonly Color TealPale = Color.FromArgb(0xEE, 0xF7, 0xF6);
        private static readonly Color TealLine = Color.FromArgb(0xB9, 0xDA, 0xD8);
        private static readonly Color Ink = Color.FromArgb(0x1E, 0x2A, 0x2B);
        private static readonly Color Muted = Color.FromArgb(0x4E, 0x73, 0x70);
        private static readonly Color Warn = Color.FromArgb(0xB0, 0x3A, 0x2E);

        private readonly Label _subtitle = new Label();
        private readonly Panel _body = new Panel();
        private readonly Button _primary = new Button();
        private readonly Button _cancel = new Button();
        private readonly bool? _force64;
        private bool _x64;
        private RadioButton _r64, _r32;
        private Label _status;
        private CheckBox _openExcel;
        private Action _onPrimary;

        public WizardForm(bool? force64)
        {
            _force64 = force64;
            Text = "Chexcel Setup";
            Font = new Font("Segoe UI", 9.5f);
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96, 96);
            ClientSize = new Size(600, 470);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            // Header
            var header = new Panel { Dock = DockStyle.Top, Height = 84, BackColor = Teal };
            var logo = new PictureBox { Image = RibbonIcons.Get("logo", 48), Size = new Size(48, 48), Location = new Point(22, 18), BackColor = Color.Transparent };
            var title = new Label
            {
                Text = "Chexcel " + Installer.Version, ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 16f),
                AutoSize = true, Location = new Point(84, 14), BackColor = Color.Transparent,
            };
            _subtitle.ForeColor = Color.FromArgb(0xCF, 0xE8, 0xE6);
            _subtitle.AutoSize = true;
            _subtitle.Location = new Point(86, 50);
            _subtitle.BackColor = Color.Transparent;
            header.Controls.AddRange(new Control[] { logo, title, _subtitle });

            // Footer
            var footer = new Panel { Dock = DockStyle.Bottom, Height = 58, BackColor = TealPale };
            footer.Paint += (s, e) => { using (var p = new Pen(TealLine)) e.Graphics.DrawLine(p, 0, 0, footer.Width, 0); };
            Style(_primary, primary: true);
            Style(_cancel, primary: false);
            _primary.Size = new Size(120, 32);
            _cancel.Size = new Size(100, 32);
            _primary.Margin = new Padding(10, 0, 0, 0);
            _cancel.Margin = new Padding(0);
            _cancel.Text = "Cancel";
            _cancel.Click += (s, e) => Close();
            _primary.Click += (s, e) => _onPrimary?.Invoke();
            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Right, FlowDirection = FlowDirection.RightToLeft, WrapContents = false,
                AutoSize = true, Padding = new Padding(0, 13, 22, 0), BackColor = Color.Transparent,
            };
            buttons.Controls.Add(_primary);
            buttons.Controls.Add(_cancel);
            footer.Controls.Add(buttons);

            _body.Dock = DockStyle.Fill;
            _body.Padding = new Padding(30, 18, 20, 10);

            Controls.Add(_body);
            Controls.Add(footer);
            Controls.Add(header);
            AcceptButton = _primary;
            CancelButton = _cancel;

            ShowWelcome();
        }

        // ---------------- pages ----------------

        private void ShowWelcome()
        {
            _subtitle.Text = "Formula explorer, audit tools and modelling shortcuts for Excel";
            _body.Controls.Clear();
            var flow = Flow();

            flow.Controls.Add(Para("Setup will add the Chexcel tab to Microsoft Excel's ribbon: the formula explorer, " +
                                   "compare, formula map, audit scans, formatting and editing shortcuts, chart builder and macro explorer.", Ink));

            string installed = Installer.InstalledVersion();
            if (installed != null)
                flow.Controls.Add(Para(installed == Installer.Version
                    ? "Chexcel " + installed + " is already installed. Setup will reinstall it."
                    : installed == Installer.EarlierBuild
                        ? "An earlier build of Chexcel is installed. Setup will update it to " + Installer.Version + "."
                        : "Chexcel " + installed + " is installed. Setup will update it to " + Installer.Version + ".", TealMid, bold: true));

            bool? detected = Installer.Excel64();
            _x64 = _force64 ?? detected ?? true;
            var info = new InfoBox();
            info.AddLine("For", Environment.UserName + " only — no administrator rights needed");
            info.AddLine("Location", Installer.InstallDir);
            info.AddLine("Excel", detected == null ? "not detected — choose below" : (detected.Value ? "64-bit" : "32-bit") + " (Chexcel " + (detected.Value ? "64" : "32") + "-bit will be installed)");
            flow.Controls.Add(info);

            if (detected == null && _force64 == null)
            {
                var choice = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 8, 0, 0) };
                _r64 = new RadioButton { Text = "64-bit Excel", Checked = true, AutoSize = true };
                _r32 = new RadioButton { Text = "32-bit Excel", AutoSize = true, Margin = new Padding(16, 3, 3, 3) };
                choice.Controls.AddRange(new Control[] { _r64, _r32 });
                flow.Controls.Add(choice);
            }

            var licence = new LinkLabel
            {
                Text = "Chexcel is free, open-source software under the MIT Licence.  View licence  ·  Third-party notices",
                AutoSize = true, MaximumSize = new Size(530, 0), Margin = new Padding(0, 14, 0, 0),
                LinkColor = TealMid, ActiveLinkColor = Teal, ForeColor = Muted,
            };
            string t = licence.Text;
            licence.Links.Add(t.IndexOf("View licence", StringComparison.Ordinal), "View licence".Length, "LICENSE.txt");
            licence.Links.Add(t.IndexOf("Third-party notices", StringComparison.Ordinal), "Third-party notices".Length, "THIRD-PARTY-NOTICES.txt");
            licence.LinkClicked += (s, e) => ShowDocument((string)e.Link.LinkData);
            _status = Para("", Warn, bold: true);
            _status.Margin = new Padding(0, 8, 0, 0);
            flow.Controls.Add(_status);
            flow.Controls.Add(licence);

            _body.Controls.Add(flow);
            _primary.Text = installed != null && installed != Installer.Version ? "Update" : "Install";
            _cancel.Visible = true;
            _onPrimary = StartInstall;
        }

        private async void StartInstall()
        {
            if (_r64 != null) _x64 = _r64.Checked;
            if (Installer.ExcelRunning())
            {
                _status.Text = "Excel is open. Save your work, close every Excel window, then click Retry.";
                _primary.Text = "Retry";
                return;
            }

            _subtitle.Text = "Installing…";
            _body.Controls.Clear();
            var flow = Flow();
            var label = Para("Preparing…", Ink);
            var bar = new ProgressBar { Width = 530, Height = 18, Margin = new Padding(0, 10, 0, 0), Style = ProgressBarStyle.Continuous };
            flow.Controls.Add(label);
            flow.Controls.Add(bar);
            _body.Controls.Add(flow);
            _primary.Enabled = false;
            _cancel.Enabled = false;

            string error = null, dest = null;
            bool x64 = _x64;
            await Task.Run(() =>
            {
                try
                {
                    dest = Installer.Install(x64, (p, s) => BeginInvoke((Action)(() => { bar.Value = p; label.Text = s; })));
                }
                catch (Exception ex) { error = ex.Message; }
            });
            if (error != null) ShowFinished(false, error);
            else ShowFinished(true, dest);
        }

        private void ShowFinished(bool ok, string detail)
        {
            _subtitle.Text = ok ? "Installation complete" : "Installation failed";
            _body.Controls.Clear();
            var flow = Flow();
            if (ok)
            {
                flow.Controls.Add(Para("Chexcel is installed.", Ink, bold: true, size: 11f));
                flow.Controls.Add(Para("Start Excel and look for the Chexcel tab on the ribbon. Select a formula cell and press " +
                                       "Ctrl+Alt+[ to explore it. All hotkeys are listed under Chexcel › About and can be changed in Settings.", Ink));
                flow.Controls.Add(Para("To remove Chexcel later: Windows Settings › Apps › Installed apps › Chexcel › Uninstall.", Muted));
                _openExcel = new CheckBox { Text = "Open Excel now", Checked = true, AutoSize = true, Margin = new Padding(0, 14, 0, 0), ForeColor = Ink };
                if (Installer.ExcelPath() == null) _openExcel.Checked = false;
                flow.Controls.Add(_openExcel);
            }
            else
            {
                flow.Controls.Add(Para("Chexcel could not be installed:", Warn, bold: true));
                flow.Controls.Add(Para(detail, Ink));
            }
            _body.Controls.Add(flow);
            _primary.Enabled = true;
            _primary.Text = ok ? "Finish" : "Close";
            _cancel.Visible = false;
            _onPrimary = () =>
            {
                if (ok && _openExcel != null && _openExcel.Checked)
                {
                    try { Process.Start(new ProcessStartInfo(Installer.ExcelPath() ?? "excel.exe") { UseShellExecute = true }); } catch { }
                }
                Close();
            };
        }

        private void ShowDocument(string name)
        {
            using (var f = new Form
            {
                Text = name == "LICENSE.txt" ? "Chexcel licence" : "Third-party notices",
                ClientSize = new Size(620, 460), StartPosition = FormStartPosition.CenterParent,
                MinimizeBox = false, MaximizeBox = false, ShowInTaskbar = false, Icon = Icon,
                Font = Font, AutoScaleMode = AutoScaleMode.Dpi,
            })
            {
                var box = new TextBox
                {
                    Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill,
                    Font = new Font("Consolas", 9.5f), BackColor = Color.White, BorderStyle = BorderStyle.None,
                    Text = Installer.ReadDocument(name).Replace("\r\n", "\n").Replace("\n", "\r\n"),
                };
                var pad = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12) };
                pad.Controls.Add(box);
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Dock = DockStyle.Bottom, Height = 34 };
                Style(ok, primary: true);
                f.Controls.Add(pad);
                f.Controls.Add(ok);
                f.AcceptButton = ok;
                f.Shown += (s, e) => { box.SelectionStart = 0; box.SelectionLength = 0; ok.Focus(); };
                f.ShowDialog(this);
            }
        }

        // ---------------- helpers ----------------

        private static FlowLayoutPanel Flow() => new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = false,
        };

        private static Label Para(string text, Color colour, bool bold = false, float size = 9.5f) => new Label
        {
            Text = text, ForeColor = colour, AutoSize = true, MaximumSize = new Size(530, 0), Margin = new Padding(0, 0, 0, 10),
            Font = new Font(bold ? "Segoe UI Semibold" : "Segoe UI", size),
        };

        private static void Style(Button b, bool primary)
        {
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = primary ? TealMid : TealLine;
            b.FlatAppearance.BorderSize = 1;
            b.BackColor = primary ? TealMid : Color.White;
            b.ForeColor = primary ? Color.White : Teal;
            b.FlatAppearance.MouseOverBackColor = primary ? Teal : TealPale;
            b.Font = new Font("Segoe UI Semibold", 9.5f);
            b.Cursor = Cursors.Hand;
            b.UseVisualStyleBackColor = false;
        }

        /// <summary>Pale panel with label / value lines.</summary>
        private sealed class InfoBox : TableLayoutPanel
        {
            public InfoBox()
            {
                ColumnCount = 2;
                AutoSize = true;
                BackColor = TealPale;
                Padding = new Padding(12, 8, 12, 8);
                Margin = new Padding(0, 4, 0, 4);
                Width = 530;
                MinimumSize = new Size(530, 0);
                ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
                ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            }

            public void AddLine(string label, string value)
            {
                Controls.Add(new Label { Text = label, ForeColor = Muted, AutoSize = true, Margin = new Padding(0, 3, 6, 3) });
                Controls.Add(new Label { Text = value, ForeColor = Ink, AutoSize = true, MaximumSize = new Size(430, 0), Margin = new Padding(0, 3, 0, 3) });
            }
        }
    }
}
