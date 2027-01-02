#if !NADABAS_TRIAL_017
using System.Drawing;
using System.Windows.Forms;

namespace Nadabas.NativeUpdate;

internal static class UpdatePrompt
{
    internal static DialogResult Show(string version)
    {
        Application.EnableVisualStyles();
        using var dialog = CreateDialog(version);
        return dialog.ShowDialog();
    }

    internal static Form CreateDialog(string version)
    {
        var dialog = new Form
        {
            Text = "NADABAS",
            Font = SystemFonts.MessageBoxFont,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterScreen,
            MinimizeBox = false,
            MaximizeBox = false,
            ShowIcon = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(16)
        };
        var layout = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Fill };
        dialog.Controls.Add(layout);
        layout.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(420, 0),
            Text = "NADABAS " + version + " is ready to install.\n\n" +
                "Select OK to install when Excel is closed. Save your work and close all Excel windows. " +
                "Wait for confirmation before reopening Excel.\n\n" +
                "Skip update keeps your current version. You can still install this update using Check for updates."
        });
        var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right, Margin = new Padding(0, 16, 0, 0) };
        layout.Controls.Add(buttons);
        var ok = new Button { AutoSize = true, Text = "OK", DialogResult = DialogResult.OK };
        var skip = new Button { AutoSize = true, Text = "Skip update", DialogResult = DialogResult.No };
        buttons.Controls.Add(ok);
        buttons.Controls.Add(skip);
        dialog.AcceptButton = ok;
        dialog.KeyPreview = true;
        dialog.KeyDown += (_, e) => { if (e.KeyCode == Keys.Escape) dialog.Close(); };
        return dialog;
    }
}
#endif
