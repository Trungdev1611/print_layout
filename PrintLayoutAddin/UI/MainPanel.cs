using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Autodesk.AutoCAD.ApplicationServices;
using PrintLayoutAddin.Core;
using AcadApp = Autodesk.AutoCAD.ApplicationServices.Application;

namespace PrintLayoutAddin.UI
{
    /// <summary>One panel for the whole flow: setup, number, build, print.</summary>
    public sealed class MainPanel : UserControl
    {
        private readonly CheckBox _useSheetSet = new CheckBox { Text = "Dùng Sheet Set (.dst)", AutoSize = true };
        private readonly TextBox _revision = new TextBox { Width = 80 };
        private readonly Button _update = MakeButton("Cập nhật khung tên");
        private readonly Button _sheetSet = MakeButton("Sheet Set…");
        private readonly Label _status = new Label { AutoSize = true, MaximumSize = new Size(260, 0) };
        private readonly Label _todo = new Label { AutoSize = true, MaximumSize = new Size(260, 0) };
        private Document _watched;
        private bool _loading;

        public MainPanel()
        {
            var stack = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = true,
                Padding = new Padding(8),
            };

            var revisionRow = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0) };
            revisionRow.Controls.Add(new Label { Text = "Phiên bản", AutoSize = true, Margin = new Padding(3, 6, 3, 0) });
            revisionRow.Controls.Add(_revision);

            stack.Controls.Add(Heading("Việc cần làm"));
            stack.Controls.Add(_todo);
            stack.Controls.Add(Heading("Cấu hình"));
            stack.Controls.Add(CommandButton("Thiết lập khung tên…", "PLFRAME_SETUP"));
            stack.Controls.Add(_useSheetSet);
            stack.Controls.Add(revisionRow);
            stack.Controls.Add(Heading("Thực hiện"));
            stack.Controls.Add(CommandButton("1. Đánh số khung", "PLSTT"));
            stack.Controls.Add(CommandButton("2. Tạo layout", "PLAYOUT"));
            stack.Controls.Add(CommandButton("3. In PDF", "PLPRINT"));
            stack.Controls.Add(Heading("Khi cần"));
            stack.Controls.Add(_update);
            stack.Controls.Add(_sheetSet);
            var replay = MakeButton("Bật lại hướng dẫn");
            replay.Click += (s, e) => { Guide.Reset(); _status.Text = "Đã bật lại các hướng dẫn."; };
            stack.Controls.Add(replay);
            stack.Controls.Add(_status);
            Controls.Add(stack);
            // The setup window picks corners without running a command; refresh on hover too.
            stack.MouseEnter += (s, e) => RefreshTodo();

            _sheetSet.Click += (s, e) => Send("PLSHEETSET");
            _update.Click += (s, e) => UpdateTitleBlocks();
            _useSheetSet.CheckedChanged += (s, e) => SaveSettings();
            _revision.Leave += (s, e) => SaveSettings();

            AcadApp.DocumentManager.DocumentActivated += (s, e) => LoadSettings();
            VisibleChanged += (s, e) => LoadSettings();
            LoadSettings();
        }

        private static Label Heading(string text) => new Label
        {
            Text = text,
            AutoSize = true,
            Font = new Font(SystemFonts.MessageBoxFont, FontStyle.Bold),
            Margin = new Padding(3, 10, 3, 3),
        };

        private static Button MakeButton(string text) => new Button { Text = text, Width = 240, Height = 30 };

        private Button CommandButton(string text, string command)
        {
            var button = MakeButton(text);
            button.Click += (s, e) => Send(command);
            return button;
        }

        private void Send(string command)
        {
            SaveSettings();
            AcadApp.DocumentManager.MdiActiveDocument?.SendStringToExecute(command + " ", true, false, false);
        }

        private void LoadSettings()
        {
            var doc = AcadApp.DocumentManager.MdiActiveDocument;
            Watch(doc);
            if (doc == null) return;
            RefreshTodo();
            _loading = true;
            try
            {
                var settings = DrawingSettings.Load(doc.Database);
                _useSheetSet.Checked = settings.UseSheetSet;
                _revision.Text = settings.Revision;
                ApplyMode();
            }
            catch (Exception ex) { _status.Text = "Không đọc được cấu hình: " + ex.Message; }
            finally { _loading = false; }
        }

        private void Watch(Document doc)
        {
            if (ReferenceEquals(doc, _watched)) return;
            if (_watched != null) _watched.CommandEnded -= OnCommandEnded;
            _watched = doc;
            if (_watched != null) _watched.CommandEnded += OnCommandEnded;
        }

        // Only our own commands: doing work after every command (U included) is what broke Ctrl+Z.
        private void OnCommandEnded(object sender, CommandEventArgs e)
        {
            var name = e.GlobalCommandName?.ToUpperInvariant();
            if (name == "PLSTT" || name == "PLAYOUT" || name == "PLAUTO" || name == "PLCLEAN"
                || name == "PLSHEETSET" || name == "PLDSTLAYOUTSYNC")
                RefreshTodo();
        }

        private void RefreshTodo()
        {
            var doc = AcadApp.DocumentManager.MdiActiveDocument;
            if (doc == null || !Visible) return;
            try
            {
                // Read only, so no document lock: locking records an undo step.
                var layouts = LayoutPlotter.GetPrintableLayouts(doc.Database).Select(l => l.Name).ToList();
                var numbers = FrameScanner.CollectNumbers(doc.Database);
                string template = Config.Instance.TemplateLayout;

                _todo.Text = string.Join("\n",
                    Step(layouts.Contains(template, StringComparer.OrdinalIgnoreCase),
                        "Có layout mẫu " + template, "tạo và chèn khung tên"),
                    Step(ViewportCornerStore.Load(doc.Name).HasValue,
                        "Đã chọn 2 góc khung nhìn", "bấm \"Thiết lập khung tên\""),
                    Step(numbers.Count > 0,
                        "Đã đánh số " + numbers.Count + " khung", "bấm \"1. Đánh số khung\""),
                    Step(numbers.Count > 0 && numbers.All(n => layouts.Contains(n, StringComparer.OrdinalIgnoreCase)),
                        "Đã tạo layout", "bấm \"2. Tạo layout\""));
            }
            catch (Exception ex) { _todo.Text = "Chưa kiểm tra được: " + ex.Message; }
        }

        private static string Step(bool done, string label, string howTo) =>
            done ? "✓ " + label : "✗ Chưa xong: " + howTo;

        private void SaveSettings()
        {
            ApplyMode();
            var doc = AcadApp.DocumentManager.MdiActiveDocument;
            if (_loading || doc == null) return;
            try
            {
                var old = DrawingSettings.Load(doc.Database);
                // Do not dirty the drawing (or its undo history) when nothing changed.
                if (old.UseSheetSet == _useSheetSet.Checked && old.Revision == _revision.Text.Trim()) return;
                using (doc.LockDocument())
                {
                    new DrawingSettings { UseSheetSet = _useSheetSet.Checked, Revision = _revision.Text.Trim() }
                        .Save(doc.Database);
                }
            }
            catch (Exception ex) { _status.Text = "Không lưu được cấu hình: " + ex.Message; }
        }

        private void ApplyMode()
        {
            bool sheetSet = _useSheetSet.Checked;
            _revision.Enabled = !sheetSet;
            _update.Enabled = !sheetSet;
            _sheetSet.Enabled = sheetSet;
        }

        private void UpdateTitleBlocks()
        {
            var doc = AcadApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;
            SaveSettings();
            try
            {
                if (!LicenseGate.Allow(doc.Editor)) return;
                using (doc.LockDocument())
                {
                    var names = LayoutPlotter.GetPrintableLayouts(doc.Database)
                        .Select(l => l.Name)
                        .Where(n => !n.Equals(Config.Instance.TemplateLayout, StringComparison.OrdinalIgnoreCase))
                        .ToList();
                    FrameMarks.Hide(doc.Database, Autodesk.AutoCAD.DatabaseServices.ObjectId.Null);
                    var result = TitleBlockDirectFill.Apply(
                        doc.Database, names,
                        FrameScanner.CollectDrawingNamesByStt(doc.Database),
                        _revision.Text.Trim());
                    _status.Text = $"Đã cập nhật {result.Texts} ô trên {result.Layouts} layout."
                        + (result.LayoutsWithoutFields.Count > 0
                            ? "\nKhông thấy ô nào: " + string.Join(", ", result.LayoutsWithoutFields)
                            : "");
                }
                doc.Editor.Regen();
            }
            catch (Exception ex) { _status.Text = "Lỗi: " + ex.Message; }
        }
    }
}
