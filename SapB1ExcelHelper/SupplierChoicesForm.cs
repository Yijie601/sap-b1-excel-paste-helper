using System.Globalization;
using SapB1ExcelHelper.Services;

namespace SapB1ExcelHelper;

/// <summary>Shows the remembered supplier choices and lets the user forget one.</summary>
public sealed class SupplierChoicesForm : Form
{
    private readonly SupplierChoiceStore _store;
    private readonly ListView _list;
    private readonly Button _forgetButton;

    public SupplierChoicesForm(SupplierChoiceStore store)
    {
        _store = store;

        Text = "Remembered Suppliers";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(720, 430);
        MinimumSize = new Size(560, 330);
        MinimizeBox = false;
        Font = new Font("Segoe UI", 10F);
        BackColor = Color.FromArgb(247, 248, 250);

        var title = new Label
        {
            Text = "Remembered suppliers",
            Font = new Font("Segoe UI Semibold", 17F),
            AutoSize = true,
            Location = new Point(24, 18)
        };
        var instructions = new Label
        {
            Text = "When the Excel supplier text matches several SAP suppliers, you choose one in SAP's list once.\n" +
                   "The helper then uses that supplier for the same text. Forget a choice to be asked again.",
            ForeColor = Color.FromArgb(85, 91, 101),
            AutoSize = true,
            Location = new Point(27, 58)
        };

        _list = new ListView
        {
            View = View.Details,
            FullRowSelect = true,
            MultiSelect = false,
            HideSelection = false,
            Location = new Point(28, 110),
            Size = new Size(648, 210),
            Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
        };
        _list.Columns.Add("Excel supplier text", 170);
        _list.Columns.Add("SAP code", 110);
        _list.Columns.Add("SAP name", 230);
        _list.Columns.Add("Chosen", 120);
        _list.SelectedIndexChanged += (_, _) => _forgetButton!.Enabled = _list.SelectedItems.Count == 1;

        _forgetButton = CreateButton("Forget", 28, 335, 110);
        _forgetButton.Enabled = false;
        _forgetButton.Click += (_, _) => ForgetSelected();

        var closeButton = CreateButton("Close", 566, 335, 110);
        closeButton.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
        closeButton.Click += (_, _) => Close();

        Controls.AddRange(new Control[] { title, instructions, _list, _forgetButton, closeButton });
        CancelButton = closeButton;
        Load += (_, _) => Reload();
    }

    private static Button CreateButton(string text, int x, int y, int width) => new()
    {
        Text = text,
        Location = new Point(x, y),
        Size = new Size(width, 38),
        FlatStyle = FlatStyle.Flat,
        BackColor = Color.White,
        Cursor = Cursors.Hand,
        Anchor = AnchorStyles.Bottom | AnchorStyles.Left
    };

    private void Reload()
    {
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var choice in _store.All())
        {
            var row = new ListViewItem(choice.ExcelText) { Tag = choice.ExcelText };
            row.SubItems.Add(choice.Code);
            row.SubItems.Add(choice.Name);
            row.SubItems.Add(choice.ChosenAt.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture));
            _list.Items.Add(row);
        }

        _list.EndUpdate();
        _forgetButton.Enabled = false;
    }

    private void ForgetSelected()
    {
        if (_list.SelectedItems.Count != 1 || _list.SelectedItems[0].Tag is not string excelText)
        {
            return;
        }

        var answer = MessageBox.Show(
            $"Forget the supplier chosen for \"{excelText}\"? Next time SAP's list opens again so you can choose.",
            "Remembered Suppliers",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question);
        if (answer != DialogResult.Yes)
        {
            return;
        }

        try
        {
            _store.Forget(excelText);
        }
        catch (Exception exception)
        {
            AppLogger.Error("SUPPLIER_CHOICES_SAVE_ERROR", exception.Message, exception);
            MessageBox.Show($"The change could not be saved.\r\n\r\n{exception.Message}", "Remembered Suppliers",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        Reload();
    }
}
