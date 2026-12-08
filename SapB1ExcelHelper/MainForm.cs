using System.Diagnostics;
using SapB1ExcelHelper.Models;
using SapB1ExcelHelper.Services;
using SapB1ExcelHelper.Services.Sap;

namespace SapB1ExcelHelper;

public sealed class MainForm : Form
{
    private const int HotkeyId = 0xB101;

    private readonly ExcelClipboardParser _parser = new();
    private readonly SupplierChoiceStore _supplierChoices = new();
    private readonly HotkeySettingsService _hotkeySettingsService = new();
    private readonly UpdateService _updateService = new();
    private readonly UpdateStateService _updateStateService = new();
    private readonly SapUiApiService _sapService;
    private readonly NotifyIcon _trayIcon;
    private readonly Label _subtitleLabel;
    private readonly Label _statusLabel;
    private readonly Label _invoiceLabel;
    private readonly Label _modeLabel;
    private readonly LinkLabel _hotkeyLabel;
    private readonly Button _runButton;
    private readonly Button _updateButton;
    private readonly ToolStripMenuItem _trayRunItem;

    private HotkeyDefinition _hotkey;
    private InvoiceClipboardData? _preparedInvoice;
    private string _lastValidationError = "Copy Excel columns B:N first.";
    private uint _lastClipboardSequence;
    private int _clipboardValidationRevision;
    private CancellationTokenSource? _clipboardValidationCancellation;
    private CancellationTokenSource? _runCancellation;
    private string? _lastFilledDocument;
    private DateTime _lastFilledAt;
    private bool _automationRunning;
    private bool _allowExit;
    private bool _hotkeyRegistered;
    private bool _updateCheckRunning;
    private bool _updatePromptOpen;

    public MainForm()
    {
        _sapService = new SapUiApiService(_supplierChoices);
        _hotkey = _hotkeySettingsService.Load();

        Text = "SAP B1 Excel Helper";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(560, 390);
        Size = new Size(640, 455);
        Font = new Font("Segoe UI", 10F);
        BackColor = Color.FromArgb(247, 248, 250);
        Icon = SystemIcons.Application;

        var header = new Label
        {
            Text = "SAP B1 Excel Helper",
            Font = new Font("Segoe UI Semibold", 20F),
            AutoSize = true,
            Location = new Point(28, 22)
        };

        _subtitleLabel = new Label
        {
            ForeColor = Color.FromArgb(85, 91, 101),
            AutoEllipsis = true,
            Location = new Point(31, 68),
            Size = new Size(560, 24),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };

        var statusPanel = new Panel
        {
            BackColor = Color.White,
            Location = new Point(30, 106),
            Size = new Size(562, 145),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };

        _statusLabel = new Label
        {
            Text = "● Waiting for Excel data",
            Font = new Font("Segoe UI Semibold", 13F),
            ForeColor = Color.FromArgb(171, 110, 0),
            AutoSize = true,
            Location = new Point(20, 17)
        };
        _invoiceLabel = new Label
        {
            Text = "Copy exactly 13 columns: B:N",
            ForeColor = Color.FromArgb(85, 91, 101),
            AutoEllipsis = true,
            Location = new Point(22, 54),
            Size = new Size(515, 25),
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };
        _modeLabel = new Label
        {
            Text = "Mode: SAP UI API • every value read back",
            AutoSize = true,
            ForeColor = Color.FromArgb(85, 91, 101),
            Location = new Point(22, 92)
        };
        _hotkeyLabel = new LinkLabel
        {
            AutoEllipsis = true,
            Location = new Point(300, 88),
            Size = new Size(240, 28),
            TextAlign = ContentAlignment.MiddleRight,
            Anchor = AnchorStyles.Top | AnchorStyles.Right
        };
        _hotkeyLabel.LinkClicked += (_, _) => OpenHotkeySettings();
        statusPanel.Controls.AddRange(new Control[]
        {
            _statusLabel, _invoiceLabel, _modeLabel, _hotkeyLabel
        });

        _runButton = CreateButton(string.Empty, 30, 278, 170);
        _runButton.BackColor = Color.FromArgb(31, 106, 68);
        _runButton.ForeColor = Color.White;
        _runButton.FlatAppearance.BorderSize = 0;
        _runButton.Click += async (_, _) => await RunAutomationAsync();

        var hotkeyButton = CreateButton("Hotkey Settings", 210, 278, 180);
        hotkeyButton.Click += (_, _) => OpenHotkeySettings();

        var suppliersButton = CreateButton("Remembered Suppliers", 400, 278, 192);
        suppliersButton.Click += (_, _) => OpenSupplierChoices();

        var logsButton = CreateButton("Open Logs", 30, 332, 170);
        logsButton.Click += (_, _) => OpenFolder(AppPaths.LogsDirectory);

        _updateButton = CreateButton("Check for Updates", 210, 332, 180);
        _updateButton.Click += async (_, _) => await CheckForUpdatesAsync(userInitiated: true);

        var minimizeButton = CreateButton("Minimize to Tray", 400, 332, 192);
        minimizeButton.Click += (_, _) => MinimizeToTray();

        Controls.AddRange(new Control[]
        {
            header, _subtitleLabel, statusPanel, _runButton,
            hotkeyButton, suppliersButton, logsButton, _updateButton, minimizeButton
        });

        var trayMenu = new ContextMenuStrip();
        trayMenu.Items.Add("Open", null, (_, _) => RestoreFromTray());
        _trayRunItem = new ToolStripMenuItem(string.Empty, null, async (_, _) => await RunAutomationAsync());
        trayMenu.Items.Add(_trayRunItem);
        trayMenu.Items.Add("Remembered Suppliers...", null, (_, _) => OpenSupplierChoices());
        trayMenu.Items.Add("Hotkey Settings...", null, (_, _) => OpenHotkeySettings());
        trayMenu.Items.Add("Check for Updates", null, async (_, _) => await CheckForUpdatesAsync(userInitiated: true));
        trayMenu.Items.Add("Open Log", null, (_, _) => OpenFolder(AppPaths.LogsDirectory));
        trayMenu.Items.Add("Stop", null, (_, _) => _runCancellation?.Cancel());
        trayMenu.Items.Add("Open Data Folder", null, (_, _) => OpenFolder(AppPaths.DataDirectory));
        trayMenu.Items.Add(new ToolStripSeparator());
        trayMenu.Items.Add("Exit", null, (_, _) => ExitApplication());

        _trayIcon = new NotifyIcon
        {
            Text = "SAP B1 Excel Helper",
            Icon = SystemIcons.Application,
            ContextMenuStrip = trayMenu,
            Visible = true
        };
        _trayIcon.DoubleClick += (_, _) => RestoreFromTray();
        RefreshHotkeyText();

        Resize += (_, _) =>
        {
            if (WindowState == FormWindowState.Minimized)
            {
                MinimizeToTray();
            }
        };
        FormClosing += OnFormClosing;
        Shown += async (_, _) =>
        {
            await Task.Delay(100);
            await ValidateCurrentClipboardAsync();
            await CheckForUpdatesAsync(userInitiated: false);
        };
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        _hotkeyRegistered = RegisterHotkey(_hotkey);
        _ = NativeMethods.AddClipboardFormatListener(Handle);

        if (!_hotkeyRegistered)
        {
            BeginInvoke(() => ShowHotkeyUnavailable(_hotkey));
        }
    }

    protected override void OnHandleDestroyed(EventArgs e)
    {
        if (_hotkeyRegistered)
        {
            _ = NativeMethods.UnregisterHotKey(Handle, HotkeyId);
            _hotkeyRegistered = false;
        }

        _ = NativeMethods.RemoveClipboardFormatListener(Handle);
        base.OnHandleDestroyed(e);
    }

    protected override void WndProc(ref Message message)
    {
        if (message.Msg == NativeMethods.WmHotkey && message.WParam.ToInt32() == HotkeyId)
        {
            _ = RunAutomationAsync();
        }
        else if (message.Msg == NativeMethods.WmClipboardUpdate && !_automationRunning &&
                 ClipboardService.Sequence != _lastClipboardSequence)
        {
            _ = ValidateClipboardAfterDelayAsync();
        }

        base.WndProc(ref message);
    }

    private static Button CreateButton(string text, int x, int y, int width) => new()
    {
        Text = text,
        Location = new Point(x, y),
        Size = new Size(width, 42),
        FlatStyle = FlatStyle.Flat,
        BackColor = Color.White,
        Cursor = Cursors.Hand
    };

    private async Task ValidateClipboardAfterDelayAsync()
    {
        _clipboardValidationCancellation?.Cancel();
        var cancellation = new CancellationTokenSource();
        _clipboardValidationCancellation = cancellation;
        var revision = ++_clipboardValidationRevision;
        try
        {
            await Task.Delay(60, cancellation.Token);
            if (_automationRunning || IsDisposed || revision != _clipboardValidationRevision)
            {
                return;
            }

            await ValidateCurrentClipboardAsync(cancellation.Token, revision: revision);
        }
        catch (OperationCanceledException)
        {
        }
        finally
        {
            if (ReferenceEquals(_clipboardValidationCancellation, cancellation))
            {
                _clipboardValidationCancellation = null;
            }

            cancellation.Dispose();
        }
    }

    private async Task<bool> ValidateCurrentClipboardAsync(
        CancellationToken cancellationToken = default,
        bool duringRun = false,
        int? revision = null)
    {
        bool IsCurrentRequest() => !IsDisposed && !Disposing && !cancellationToken.IsCancellationRequested &&
            (duringRun || !_automationRunning) &&
            (revision is null || revision == _clipboardValidationRevision);

        try
        {
            var clipboard = await ClipboardService.ReadTextAsync(cancellationToken);
            if (!IsCurrentRequest())
            {
                return false;
            }

            if (clipboard.Sequence != ClipboardService.Sequence)
            {
                if (!duringRun)
                {
                    _ = ValidateClipboardAfterDelayAsync();
                }
                return false;
            }

            if (clipboard.Text is null)
            {
                SetNotReady("Clipboard does not contain Excel text.");
                return false;
            }

            var invoice = _parser.Parse(clipboard.Text);
            _preparedInvoice = invoice;
            _lastClipboardSequence = clipboard.Sequence;
            _lastValidationError = string.Empty;
            SetReady(invoice);
            return true;
        }
        catch (OperationCanceledException)
        {
            return false;
        }
        catch (ClipboardValidationException exception)
        {
            if (IsCurrentRequest())
            {
                SetNotReady(exception.Message);
            }
            return false;
        }
        catch (Exception exception)
        {
            if (IsCurrentRequest())
            {
                SetNotReady($"Unable to read clipboard: {exception.Message}");
            }
            return false;
        }
    }

    private async Task RunAutomationAsync()
    {
        if (_automationRunning || _updatePromptOpen)
        {
            return;
        }

        _clipboardValidationCancellation?.Cancel();
        ++_clipboardValidationRevision;
        _automationRunning = true;
        _runButton.Enabled = false;
        _trayRunItem.Enabled = false;
        using var cancellation = new CancellationTokenSource();
        _runCancellation = cancellation;
        InvoiceClipboardData? invoice = null;
        var started = Stopwatch.StartNew();

        try
        {
            if (_preparedInvoice is null || ClipboardService.Sequence != _lastClipboardSequence)
            {
                if (!await ValidateCurrentClipboardAsync(cancellation.Token, duringRun: true))
                {
                    if (!cancellation.IsCancellationRequested && !IsDisposed && !Disposing)
                    {
                        ShowError(string.IsNullOrEmpty(_lastValidationError)
                            ? "The clipboard changed during validation. Copy Excel B:N again."
                            : _lastValidationError);
                    }
                    return;
                }
            }

            invoice = _preparedInvoice!;
            if (!ConfirmRefill(invoice))
            {
                SetReady(invoice, $"{invoice.DocumentNumber} was not filled again.");
                return;
            }

            SetWorking("Connecting to SAP...");
            var progress = new Progress<SapWriteProgress>(update =>
            {
                if (!_automationRunning || IsDisposed || Disposing)
                {
                    return;
                }

                SetWorking(update.Message);
                if (update.NeedsUser)
                {
                    _trayIcon.ShowBalloonTip(10000, "Choose the supplier in SAP", update.Message, ToolTipIcon.Info);
                }
            });

            AppLogger.Detail(
                $"RUN {invoice.DocumentNumber}: supplier \"{invoice.SupplierName}\", {invoice.Items.Count} item row(s), date {invoice.SapDate}");
            SapWriteResult result;
            try
            {
                result = await _sapService.WriteAsync(invoice, progress, cancellation.Token);
            }
            catch (SapInvoiceHasDataException hasData)
            {
                AppLogger.Detail($"RUN {invoice.DocumentNumber}: {hasData.Message}");
                if (IsDisposed || Disposing)
                {
                    return;
                }

                if (!ConfirmClear(hasData.Summary))
                {
                    SetStopped("Not filled: the A/P Invoice in SAP already has data. Open a new one, or press the hotkey again to clear it.");
                    return;
                }

                result = await _sapService.WriteAsync(invoice, progress, cancellation.Token, discardExisting: true);
            }
            AppLogger.Success(invoice.SupplierName, invoice.DocumentNumber, result.ItemRows, result.Duration);
            _lastFilledDocument = invoice.DocumentNumber;
            _lastFilledAt = DateTime.Now;
            if (IsDisposed || Disposing)
            {
                return;
            }

            SetReady(invoice,
                $"Filled and checked in {result.Duration.TotalSeconds:0.0}s ({result.SupplierCode}). Review SAP, then click Add.");
            ShowSuccess(invoice, result);
        }
        catch (OperationCanceledException)
        {
            started.Stop();
            AppLogger.Failure(invoice?.SupplierName, invoice?.DocumentNumber, invoice?.Items.Count ?? 0,
                started.Elapsed, "Stopped by the user.");
            if (!IsDisposed && !Disposing)
            {
                SetStopped("Stopped. The SAP invoice may be partly filled: check it before Add.");
            }
        }
        catch (Exception exception)
        {
            started.Stop();
            var expected = exception is SapWriteException or SapConnectionException or SapUiException;
            AppLogger.Failure(invoice?.SupplierName, invoice?.DocumentNumber, invoice?.Items.Count ?? 0,
                started.Elapsed, expected ? exception.Message : exception.ToString());
            if (!IsDisposed && !Disposing)
            {
                var message = expected ? exception.Message : $"Unexpected error: {exception.Message}";
                SetStopped(message);
                ShowError(message);
            }
        }
        finally
        {
            _runCancellation = null;
            _automationRunning = false;
            if (!IsDisposed)
            {
                _runButton.Enabled = true;
                _trayRunItem.Enabled = true;
                if (ClipboardService.Sequence != _lastClipboardSequence)
                {
                    _ = ValidateClipboardAfterDelayAsync();
                }
            }
        }
    }

    private async Task CheckForUpdatesAsync(bool userInitiated)
    {
        if (_updateCheckRunning)
        {
            return;
        }

        if (_automationRunning)
        {
            if (userInitiated)
            {
                _trayIcon.ShowBalloonTip(1800,
                    "Update check",
                    "Wait for the current SAP fill to finish before checking for updates.",
                    ToolTipIcon.Info);
            }

            return;
        }

        if (!userInitiated &&
            !_updateStateService.IsAutomaticCheckDue(TimeSpan.FromHours(12)))
        {
            return;
        }

        _updateCheckRunning = true;
        _updateButton.Enabled = false;
        var checkAttempted = false;
        try
        {
            checkAttempted = true;
            var update = await _updateService.CheckForUpdateAsync();
            if (_automationRunning || IsDisposed || Disposing)
            {
                checkAttempted = false;
                return;
            }
            if (update is null)
            {
                if (userInitiated)
                {
                    MessageBox.Show(
                        $"You already have the newest version ({UpdateService.CurrentVersion}).",
                        "No update available",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }

                return;
            }

            string? installerPath;
            _updatePromptOpen = true;
            try
            {
                using var updateForm = new UpdateForm(update, _updateService);
                var result = Visible
                    ? updateForm.ShowDialog(this)
                    : updateForm.ShowDialog();
                if (result != DialogResult.OK || string.IsNullOrWhiteSpace(updateForm.InstallerPath))
                {
                    return;
                }

                installerPath = updateForm.InstallerPath;
            }
            finally
            {
                _updatePromptOpen = false;
            }

            try
            {
                Process.Start(new ProcessStartInfo(installerPath)
                {
                    UseShellExecute = true
                });
            }
            catch (Exception exception)
            {
                AppLogger.Error("UPDATE_INSTALLER_LAUNCH_ERROR", exception.Message, exception);
                MessageBox.Show(
                    $"The update was downloaded and verified, but the setup wizard could not be opened.\r\n\r\n{exception.Message}",
                    "Unable to open update",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return;
            }

            _allowExit = true;
            _trayIcon.Visible = false;
            Application.Exit();
        }
        catch (Exception exception)
        {
            AppLogger.Error("UPDATE_CHECK_ERROR", exception.Message, exception);
            if (userInitiated && !_automationRunning && !IsDisposed && !Disposing)
            {
                MessageBox.Show(
                    $"Unable to check for updates.\r\n\r\n{exception.Message}",
                    "Update check failed",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }
        finally
        {
            if (checkAttempted)
            {
                _updateStateService.RecordCheck();
            }

            _updateCheckRunning = false;
            if (!IsDisposed)
            {
                _updateButton.Enabled = true;
            }
        }
    }

    /// <summary>
    /// After Add, SAP shows a new empty A/P Invoice, so a second hotkey press
    /// would pass every SAP check and create a duplicate. Ask first.
    /// </summary>
    private bool ConfirmRefill(InvoiceClipboardData invoice)
    {
        if (!string.Equals(invoice.DocumentNumber, _lastFilledDocument, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        var answer = MessageBox.Show(
            $"{invoice.DocumentNumber} was already filled into SAP at {_lastFilledAt:HH:mm}.\r\n\r\n" +
            "Fill it again into the active A/P Invoice? Choose No if it was already added.",
            "Fill the same invoice again?",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning,
            MessageBoxDefaultButton.Button2);
        return answer == DialogResult.Yes;
    }

    private static bool ConfirmClear(string summary) => MessageBox.Show(
        $"The A/P Invoice in SAP already has data: {summary}.\r\n\r\n" +
        "Clear it and fill it again from Excel? It has not been added, so nothing saved changes. " +
        "If SAP then asks whether to continue without saving, click Yes in SAP.",
        "Clear the A/P Invoice?",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Question,
        MessageBoxDefaultButton.Button2) == DialogResult.Yes;

    private void SetReady(InvoiceClipboardData invoice, string? detail = null)
    {
        _statusLabel.Text = "● Ready";
        _statusLabel.ForeColor = Color.FromArgb(22, 125, 72);
        if (detail is not null)
        {
            _invoiceLabel.Text = detail;
            return;
        }

        _invoiceLabel.Text =
            $"{invoice.DocumentNumber}  •  {invoice.SupplierName}  •  {invoice.Items.Count} row(s)  •  {invoice.SapDate}";
    }

    private void SetNotReady(string message, bool keepInvoice = false)
    {
        if (!keepInvoice)
        {
            _preparedInvoice = null;
        }

        _lastValidationError = message;
        _statusLabel.Text = "● Not ready";
        _statusLabel.ForeColor = Color.FromArgb(177, 63, 48);
        _invoiceLabel.Text = message;
    }

    private void SetStopped(string message)
    {
        // Keep the prepared invoice: after checking SAP the user can open a new
        // A/P Invoice and run the same copy again.
        _statusLabel.Text = "● Stopped — check SAP";
        _statusLabel.ForeColor = Color.FromArgb(177, 63, 48);
        _invoiceLabel.Text = message;
    }

    private void SetWorking(string message)
    {
        _statusLabel.Text = "● Working";
        _statusLabel.ForeColor = Color.FromArgb(33, 99, 178);
        _invoiceLabel.Text = message;
    }

    private void ShowSuccess(InvoiceClipboardData invoice, SapWriteResult result)
    {
        _trayIcon.BalloonTipTitle = $"✓ {invoice.DocumentNumber}";
        _trayIcon.BalloonTipText =
            $"{result.SupplierCode} {result.SupplierName}: {result.ItemRows} item row(s) filled and checked in {result.Duration.TotalSeconds:0.0}s. Review SAP, then click Add.";
        _trayIcon.BalloonTipIcon = ToolTipIcon.Info;
        _trayIcon.ShowBalloonTip(1800);
    }

    private static void ShowError(string message) => MessageBox.Show(
        message,
        "SAP B1 Excel Helper",
        MessageBoxButtons.OK,
        MessageBoxIcon.Error);

    private void OpenSupplierChoices()
    {
        using var form = new SupplierChoicesForm(_supplierChoices);
        if (Visible)
        {
            form.ShowDialog(this);
        }
        else
        {
            form.ShowDialog();
        }
    }

    private void OpenHotkeySettings()
    {
        if (_automationRunning)
        {
            _trayIcon.ShowBalloonTip(1800,
                "Hotkey settings",
                "Wait for the current SAP fill to finish before changing the hotkey.",
                ToolTipIcon.Info);
            return;
        }

        var originalHotkey = _hotkey;
        UnregisterHotkey();

        using var form = new HotkeySettingsForm(originalHotkey);
        if (form.ShowDialog(this) != DialogResult.OK)
        {
            _hotkeyRegistered = RegisterHotkey(originalHotkey);
            if (!_hotkeyRegistered)
            {
                ShowHotkeyUnavailable(originalHotkey);
            }

            return;
        }

        var selectedHotkey = form.SelectedHotkey;
        if (!RegisterHotkey(selectedHotkey))
        {
            _hotkeyRegistered = RegisterHotkey(originalHotkey);
            ShowHotkeyUnavailable(selectedHotkey);
            return;
        }

        _hotkeyRegistered = true;
        try
        {
            _hotkeySettingsService.Save(selectedHotkey);
            _hotkey = selectedHotkey;
            RefreshHotkeyText();
        }
        catch (Exception exception)
        {
            AppLogger.Error("HOTKEY_SAVE_ERROR", exception.Message, exception);
            UnregisterHotkey();
            _hotkeyRegistered = RegisterHotkey(originalHotkey);
            MessageBox.Show(
                $"The hotkey could not be saved. The previous shortcut remains active.\r\n\r\n{exception.Message}",
                "Hotkey settings",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private bool RegisterHotkey(HotkeyDefinition hotkey) =>
        NativeMethods.RegisterHotKey(
            Handle,
            HotkeyId,
            (uint)hotkey.Modifiers | NativeMethods.ModNoRepeat,
            hotkey.VirtualKey);

    private void UnregisterHotkey()
    {
        if (!_hotkeyRegistered)
        {
            return;
        }

        _ = NativeMethods.UnregisterHotKey(Handle, HotkeyId);
        _hotkeyRegistered = false;
    }

    private void RefreshHotkeyText()
    {
        var hotkeyText = _hotkey.DisplayText;
        _subtitleLabel.Text = $"Copy Excel B:N, open a new A/P Invoice in SAP, then press {hotkeyText}.";
        _hotkeyLabel.Text = $"Hotkey: {hotkeyText}";
        _runButton.Text = $"Run Now ({hotkeyText})";
        _trayRunItem.Text = $"Run Now ({hotkeyText})";
    }

    private static void ShowHotkeyUnavailable(HotkeyDefinition hotkey) => MessageBox.Show(
        $"{hotkey.DisplayText} is already being used by Windows or another program. Choose a different shortcut in Hotkey Settings.",
        "Hotkey unavailable",
        MessageBoxButtons.OK,
        MessageBoxIcon.Warning);

    private static void OpenFolder(string folder)
    {
        Directory.CreateDirectory(folder);
        Process.Start(new ProcessStartInfo("explorer.exe", folder) { UseShellExecute = true });
    }

    private void MinimizeToTray()
    {
        Hide();
        ShowInTaskbar = false;
    }

    private void RestoreFromTray()
    {
        ShowInTaskbar = true;
        Show();
        WindowState = FormWindowState.Normal;
        Activate();
    }

    private void ExitApplication()
    {
        if (_automationRunning)
        {
            var answer = MessageBox.Show(
                "The helper is filling SAP. Stop and exit? The A/P Invoice stays partly filled: check it before Add.",
                "SAP B1 Excel Helper",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning,
                MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes)
            {
                return;
            }
        }

        // Closing cancels a run; a SAP call that hangs is abandoned after a few seconds.
        _allowExit = true;
        _trayIcon.Visible = false;
        Close();
    }

    private void OnFormClosing(object? sender, FormClosingEventArgs eventArgs)
    {
        _clipboardValidationCancellation?.Cancel();
        if (!_allowExit && eventArgs.CloseReason == CloseReason.UserClosing)
        {
            eventArgs.Cancel = true;
            MinimizeToTray();
            return;
        }

        _runCancellation?.Cancel();
        _sapService.Dispose();
        _trayIcon.Visible = false;
        _trayIcon.Dispose();
    }
}
