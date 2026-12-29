using System.Drawing;
using System.Windows.Forms;
using Registry = Microsoft.Win32.Registry;
using AcadApp = Autodesk.AutoCAD.ApplicationServices.Application;

namespace PrintLayoutAddin.UI
{
    /// <summary>Short how-to popups for first-time users; each can be switched off.</summary>
    public static class Guide
    {
        private const string Key = @"Software\PrintLayoutAddin\Guide";

        /// <summary>False only when the user presses the cancel button.</summary>
        public static bool Show(string id, string message, string cancelText = null)
        {
            if (IsOff(id)) return true;

            using (var form = new Form
            {
                Text = "Hướng dẫn",
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterScreen,
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false,
                AutoScaleMode = AutoScaleMode.Font,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(12),
                Font = SystemFonts.MessageBoxFont,
            })
            {
                var stack = new FlowLayoutPanel
                {
                    FlowDirection = FlowDirection.TopDown,
                    WrapContents = false,
                    AutoSize = true,
                };
                stack.Controls.Add(new Label { Text = message, AutoSize = true, MaximumSize = new Size(420, 0) });
                var never = new CheckBox { Text = "Không hiện lại", AutoSize = true, Margin = new Padding(3, 14, 3, 6) };
                stack.Controls.Add(never);

                var buttons = new FlowLayoutPanel { AutoSize = true };
                var ok = new Button { Text = "Tiếp tục", DialogResult = DialogResult.OK, Width = 110, Height = 30 };
                buttons.Controls.Add(ok);
                if (cancelText != null)
                    buttons.Controls.Add(new Button { Text = cancelText, DialogResult = DialogResult.Cancel, Width = 150, Height = 30 });
                stack.Controls.Add(buttons);
                form.Controls.Add(stack);
                form.AcceptButton = ok;

                var result = AcadApp.ShowModalDialog(form);
                if (never.Checked) TurnOff(id);
                return cancelText == null || result == DialogResult.OK;
            }
        }

        /// <summary>Show every popup again.</summary>
        public static void Reset() => Registry.CurrentUser.DeleteSubKeyTree(Key, false);

        private static bool IsOff(string id)
        {
            using (var key = Registry.CurrentUser.OpenSubKey(Key))
                return key?.GetValue(id) != null;
        }

        private static void TurnOff(string id)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(Key))
                key?.SetValue(id, 1);
        }
    }
}
