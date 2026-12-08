using SapB1ExcelHelper.Models;
using SapB1ExcelHelper.Services;
using SapB1ExcelHelper.Services.Sap;

if (args.Length == 1 && args[0] == NativeClipboardTests.ChildFlag)
{
    return NativeClipboardTests.RunIsolatedChild();
}

// Keep logs and settings the tests touch out of the real helper's data folder.
var testDataDirectory = Path.Combine(Path.GetTempPath(), $"sap-helper-tests-{Guid.NewGuid():N}");
Environment.SetEnvironmentVariable("SAP_B1_EXCEL_HELPER_DATA_DIR", testDataDirectory);

var tests = new List<(string Name, Action Run)>
{
    ("Parses valid multi-row invoice and preserves blank columns", ParsesValidInvoice),
    ("Keeps the COL33 item block at SAP Code instead of Supplier Name", BuildsExpectedCol33ItemBlock),
    ("Uses the first B:D header once and builds fifty E:N item rows", BuildsFiftyRowInvoice),
    ("Supports every documented date format", SupportsDateFormats),
    ("Rejects multiple invoices", RejectsMultipleInvoices),
    ("Rejects Excel headers", RejectsHeader),
    ("Rejects an incorrect column count", RejectsWrongColumnCount),
    ("Rejects a selected row without an SAP item code", RejectsMissingItemCode),
    ("Uses the Excel supplier name directly", UsesSupplierNameDirectly),
    ("Compares stable and prerelease semantic versions", ComparesSemanticVersions),
    ("Selects the newest compatible GitHub release asset", SelectsNewestUpdate),
    ("Verifies an update installer SHA-256 digest", VerifiesUpdateDigest),
    ("Validates and persists custom global hotkeys", HandlesCustomHotkeys),
    ("Handles Excel quoted cells without changing item columns", HandlesQuotedCells),
    ("Rejects embedded cell separators before sending anything to SAP", RejectsEmbeddedSeparators),
    ("Formats SAP dates independently of Windows culture", FormatsInvariantDate),
    ("Recovers from clipboard contention asynchronously", RecoversFromClipboardContention),
    ("Bounds clipboard retries and supports cancellation", BoundsClipboardRetries),
    ("Compares SAP read-back values with Excel values", ComparesSapValues),
    ("Remembers supplier choices across restarts and forgets them", PersistsSupplierChoices),
    ("Ignores a damaged supplier choices file", IgnoresDamagedSupplierChoices),
    ("Fills header and items in order, reads back, never clicks Add", FillsInvoiceInOrder),
    ("Refuses a window that is not a new A/P Invoice without writing", RefusesWrongWindow),
    ("Refuses an A/P Invoice that already has data without writing", RefusesInvoiceWithData),
    ("Clears an unsaved invoice with data and fills it, when asked to", ClearsAndRefills),
    ("Fills nothing when SAP's question to discard is answered No", KeepsDataWhenSapAnswerIsNo),
    ("Fills nothing when SAP cannot clear the invoice", StopsWhenSapCannotClear),
    ("Fills nothing when SAP stays in Find mode", StopsWhenSapStaysInFindMode),
    ("Never clears a saved invoice", NeverClearsSavedInvoice),
    ("Shows an item column hidden on this PC before filling", ShowsHiddenColumn),
    ("Fills nothing when a needed hidden column cannot be shown", StopsAtUnshowableColumn),
    ("Leaves hidden columns alone when Excel has nothing for them", IgnoresUnneededHiddenColumn),
    ("Waits for the user's pick in SAP's supplier list and remembers it", WaitsForSupplierPick),
    ("Uses a remembered supplier code without opening SAP's list", UsesRememberedSupplier),
    ("Stops before the Posting Date when SAP's list is closed without a pick", StopsWhenListClosed),
    ("Stops before the Posting Date when no supplier matches", StopsWhenNoSupplierMatches),
    ("Stops after the pick timeout", StopsAfterPickTimeout),
    ("Cancellation stops the wait for SAP's supplier list", CancelsDuringSupplierPick),
    ("Keeps waiting through brief SAP errors after the supplier pick", WaitsThroughBriefSapErrors),
    ("Forgets a remembered supplier code SAP no longer accepts", ForgetsRejectedRememberedSupplier),
    ("Continues when the supplier choice cannot be saved", ContinuesWhenChoiceCannotBeSaved),
    ("Stops when SAP opens a message in the middle of the items", StopsAtUnexpectedWindow),
    ("Accepts a zero Unit Price that SAP shows as blank", AcceptsBlankZeroPrice),
    ("Stops when an item row reads back different from Excel", StopsAtItemMismatch),
    ("Stops when a header field reads back different from Excel", StopsAtHeaderMismatch),
    ("Stops when SAP rejects a VAT code", StopsAtRejectedVatCode),
    ("Stops when SAP does not add the next item row", StopsWhenNoNewRow)
};

if (args.Contains(NativeClipboardTests.IntegrationFlag, StringComparer.Ordinal))
{
    tests.Add(("Exercises Win32 clipboard in a private noninteractive window station", NativeClipboardTests.RunInIsolatedProcess));
}
else
{
    Console.WriteLine(NativeClipboardTests.NotRequestedMessage);
}

var failures = 0;
foreach (var test in tests)
{
    try
    {
        test.Run();
        Console.WriteLine($"PASS  {test.Name}");
    }
    catch (Exception exception)
    {
        failures++;
        Console.Error.WriteLine($"FAIL  {test.Name}: {exception.Message}");
    }
}

Console.WriteLine($"{tests.Count - failures}/{tests.Count} smoke tests passed.");
try
{
    Directory.Delete(testDataDirectory, true);
}
catch (IOException)
{
}
catch (UnauthorizedAccessException)
{
}

return failures == 0 ? 0 : 1;

static void ParsesValidInvoice()
{
    var parser = new ExcelClipboardParser();
    var row1 = Row("LIM SOON POH TRADING", "13-08-2026", "260813/162", "ITEM-1", "OUTLET-A", "2", "20", "10", "SST", "", "0", "", "WH01");
    var row2 = Row("lim soon poh trading", "13/08/2026", "260813/162", "ITEM-2", "OUTLET-B", "1", "5", "5", "SST", "D01", "0", "EA", "WH01");
    var invoice = parser.Parse(row1 + "\r\n" + row2 + "\r\n");

    Equal("LIM SOON POH TRADING", invoice.SupplierName);
    Equal("260813/162", invoice.DocumentNumber);
    Equal("13.08.26", invoice.SapDate);
    Equal(2, invoice.Items.Count);
    Equal(string.Join('\t', "ITEM-1", "OUTLET-A", "2", "20", "10", "SST", "", "0", "", "WH01"), invoice.Items[0].ToClipboardRow());
    True(invoice.ItemClipboardBlock.Contains("\r\n", StringComparison.Ordinal), "Expected CRLF between item rows.");
}

static void SupportsDateFormats()
{
    var parser = new ExcelClipboardParser();
    foreach (var date in new[] { "13-08-2026", "13/08/2026", "13.08.2026", "2026-08-13" })
    {
        var invoice = parser.Parse(Row("Supplier", date, "REF", "I", "O", "1", "1", "1", "V", "", "0", "", "W"));
        Equal("13.08.26", invoice.SapDate);
    }
}

static void BuildsExpectedCol33ItemBlock()
{
    var parser = new ExcelClipboardParser();
    var row1 = Row(
        "COL33 PTE.LTD",
        "03-08-2026",
        "COL26080630_F",
        "PROC-Chives&PorkDumplings",
        "O-HW",
        "15",
        "",
        "7.5",
        "TX7",
        "",
        "",
        "",
        "S-HW");
    var row2 = Row(
        "COL33 PTE.LTD",
        "03-08-2026",
        "COL26080630_F",
        "PROC-Chives&PorkDumplings",
        "O-HW",
        "3",
        "",
        "0",
        "TX7",
        "",
        "",
        "",
        "S-HW");

    var invoice = parser.Parse(row1 + "\r\n" + row2);
    Equal("COL33 PTE.LTD", invoice.SupplierName);
    Equal("COL26080630_F", invoice.DocumentNumber);
    Equal("03.08.26", invoice.SapDate);
    Equal(
        "PROC-Chives&PorkDumplings\tO-HW\t15\t\t7.5\tTX7\t\t\t\tS-HW\r\n" +
        "PROC-Chives&PorkDumplings\tO-HW\t3\t\t0\tTX7\t\t\t\tS-HW",
        invoice.ItemClipboardBlock);
}

static void BuildsFiftyRowInvoice()
{
    var parser = new ExcelClipboardParser();
    var rows = Enumerable.Range(1, 50)
        .Select(index => Row(
            index == 1 ? "COL33 PTE.LTD" : "",
            index == 1 ? "03-08-2026" : "",
            index == 1 ? "COL26080630_F" : "",
            $"ITEM-{index:00}",
            "O-HW",
            index.ToString(),
            "",
            "7.5",
            "TX7",
            "",
            "",
            "",
            "S-HW"));

    var invoice = parser.Parse(string.Join("\r\n", rows));
    Equal("COL33 PTE.LTD", invoice.SupplierName);
    Equal("COL26080630_F", invoice.DocumentNumber);
    Equal("03.08.26", invoice.SapDate);
    Equal(50, invoice.Items.Count);

    var itemRows = invoice.ItemClipboardBlock.Split("\r\n", StringSplitOptions.None);
    Equal(50, itemRows.Length);
    True(itemRows[0].StartsWith("ITEM-01\tO-HW\t1\t", StringComparison.Ordinal),
        "The first item row did not start at Excel column E.");
    True(itemRows[49].StartsWith("ITEM-50\tO-HW\t50\t", StringComparison.Ordinal),
        "The fiftieth item row was not preserved.");
    True(!invoice.ItemClipboardBlock.Contains(invoice.SupplierName, StringComparison.Ordinal),
        "Supplier Name leaked into the E:N item block.");
}

static void RejectsMultipleInvoices()
{
    var parser = new ExcelClipboardParser();
    var text = Row("Supplier", "13-08-2026", "REF-1", "I", "O", "1", "1", "1", "V", "", "0", "", "W") + "\r\n" +
               Row("Supplier", "13-08-2026", "REF-2", "I", "O", "1", "1", "1", "V", "", "0", "", "W");
    Throws<ClipboardValidationException>(() => parser.Parse(text), "Multiple invoices detected.");
}

static void RejectsHeader()
{
    var parser = new ExcelClipboardParser();
    var text = Row("Supplier Name", "Document Date", "Document Number", "Item", "Outlet", "QTY", "Total", "Price", "VAT", "Department", "Discount", "UoM", "Whse");
    Throws<ClipboardValidationException>(() => parser.Parse(text), "Excel header detected");
}

static void RejectsWrongColumnCount()
{
    var parser = new ExcelClipboardParser();
    Throws<ClipboardValidationException>(
        () => parser.Parse(string.Join('\t', Enumerable.Repeat("x", 12))),
        "13 columns");
}

static void RejectsMissingItemCode()
{
    var parser = new ExcelClipboardParser();
    Throws<ClipboardValidationException>(
        () => parser.Parse(Row("Supplier", "13-08-2026", "REF", "", "O", "1", "1", "1", "V", "", "0", "", "W")),
        "SAP Code / Item No. is required");
}

static void UsesSupplierNameDirectly()
{
    var parser = new ExcelClipboardParser();
    var invoice = parser.Parse(Row(
        "Supplier Name From Excel",
        "13-08-2026",
        "REF",
        "ITEM",
        "OUTLET",
        "1",
        "1",
        "1",
        "SST",
        "",
        "0",
        "",
        "WH01"));

    Equal("Supplier Name From Excel", invoice.SupplierName);
}

static void ComparesSemanticVersions()
{
    var beta2 = SemanticVersion.Parse("v0.1.0-beta.2");
    var beta3 = SemanticVersion.Parse("0.1.0-beta.3+build.99");
    var stable = SemanticVersion.Parse("0.1.0");
    var nextMinorBeta = SemanticVersion.Parse("0.2.0-beta.1");

    True(beta3 > beta2, "beta.3 should be newer than beta.2.");
    True(stable > beta3, "A stable release should be newer than its prereleases.");
    True(nextMinorBeta > stable, "A newer minor prerelease should have a newer core version.");
    Equal("0.1.0-beta.3", beta3.ToString());
    True(SemanticVersion.Parse("0.2.0-beta.1") > SemanticVersion.Parse("0.2.0-alpha.ci.35"),
        "A CI test build must be offered the 0.2.0 beta release as an update.");
}

static void SelectsNewestUpdate()
{
    const string digest = "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef";
    var json = $$"""
        [
          {
            "tag_name": "v0.1.0-beta.3",
            "name": "Beta 3",
            "body": "Update prompt",
            "html_url": "https://github.com/Yijie601/sap-b1-excel-paste-helper/releases/tag/v0.1.0-beta.3",
            "draft": false,
            "prerelease": true,
            "assets": [
              {
                "name": "SapB1ExcelHelper-Setup-0.1.0-beta.3-win-x64.exe",
                "state": "uploaded",
                "browser_download_url": "https://github.com/Yijie601/sap-b1-excel-paste-helper/releases/download/v0.1.0-beta.3/SapB1ExcelHelper-Setup-0.1.0-beta.3-win-x64.exe",
                "size": 123456,
                "digest": "sha256:{{digest}}"
              }
            ]
          },
          {
            "tag_name": "v0.1.0-beta.1",
            "name": "Old beta",
            "body": "",
            "html_url": "https://github.com/Yijie601/sap-b1-excel-paste-helper/releases/tag/v0.1.0-beta.1",
            "draft": false,
            "prerelease": true,
            "assets": []
          }
        ]
        """;

    var update = UpdateService.SelectAvailableUpdate(
        json,
        SemanticVersion.Parse("0.1.0-beta.2"));
    True(update is not null, "Expected beta.3 update for a beta.2 installation.");
    Equal("0.1.0-beta.3", update!.Version.ToString());
    Equal(digest, update.Sha256Digest);

    var stableUserUpdate = UpdateService.SelectAvailableUpdate(
        json.Replace("v0.1.0-beta.3", "v0.2.0-beta.1", StringComparison.Ordinal)
            .Replace("0.1.0-beta.3", "0.2.0-beta.1", StringComparison.Ordinal),
        SemanticVersion.Parse("0.1.0"));
    True(stableUserUpdate is null, "Stable users must not receive prerelease updates.");
}

static void VerifiesUpdateDigest()
{
    var file = Path.Combine(Path.GetTempPath(), $"sap-helper-digest-{Guid.NewGuid():N}.tmp");
    try
    {
        File.WriteAllText(file, "abc");
        var valid = UpdateService.VerifySha256Async(
                file,
                "BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD")
            .GetAwaiter()
            .GetResult();
        True(valid, "Known SHA-256 digest did not match.");
    }
    finally
    {
        File.Delete(file);
    }
}

static void HandlesCustomHotkeys()
{
    var functionKey = new HotkeyDefinition(0x78, HotkeyModifiers.None);
    True(functionKey.IsSupported(out _), "F9 should be allowed without a modifier.");
    Equal("F9", functionKey.DisplayText);

    var combination = new HotkeyDefinition(
        0x4B,
        HotkeyModifiers.Control | HotkeyModifiers.Shift);
    True(combination.IsSupported(out _), "Ctrl + Shift + K should be supported.");
    Equal("Ctrl + Shift + K", combination.DisplayText);

    var bareLetter = new HotkeyDefinition(0x4B, HotkeyModifiers.None);
    True(!bareLetter.IsSupported(out _), "Bare letter keys should not be registered globally.");

    var temporaryDirectory = Path.Combine(Path.GetTempPath(), $"sap-helper-hotkey-{Guid.NewGuid():N}");
    var file = Path.Combine(temporaryDirectory, "hotkey.json");
    try
    {
        var service = new HotkeySettingsService(file);
        service.Save(combination);
        Equal(combination, service.Load());
    }
    finally
    {
        Directory.Delete(temporaryDirectory, true);
    }
}

static void HandlesQuotedCells()
{
    var invoice = new ExcelClipboardParser().Parse(Row("\"Supplier \"\"One\"\"\"", "03-08-2026", "\"REF-1\"", "ITEM-1", "O", "1", "", "0", "V", "", "", "", "W") + "\r\n");
    Equal("Supplier \"One\"", invoice.SupplierName);
    Equal("REF-1", invoice.DocumentNumber);
    Equal("ITEM-1\tO\t1\t\t0\tV\t\t\t\tW", invoice.ItemClipboardBlock);
}

static void RejectsEmbeddedSeparators()
{
    foreach (var value in new[] { "\"ITEM\nSECOND\"", "\"ITEM\tSECOND\"", "ITEM\0SECOND" })
    {
        Throws<ClipboardValidationException>(() => new ExcelClipboardParser().Parse(
            Row("Supplier", "03-08-2026", "REF", value, "O", "1", "", "0", "V", "", "", "", "W")), "inside a cell");
    }
    Throws<ClipboardValidationException>(() => new ExcelClipboardParser().Parse("\"incomplete"), "incomplete");
}

static void FormatsInvariantDate()
{
    var previous = System.Globalization.CultureInfo.CurrentCulture;
    try
    {
        System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.GetCultureInfo("th-TH");
        Equal("03.08.26", ExampleInvoice().SapDate);
        Equal("20260803", ExampleInvoice().SapPostingDateValue);
    }
    finally
    {
        System.Globalization.CultureInfo.CurrentCulture = previous;
    }
}

static void RecoversFromClipboardContention()
{
    var attempts = 0;
    var notifications = 0;
    var task = ClipboardRetry.RunAsync(() => (++attempts >= 4, 42), onBusy: () => notifications++);
    True(!task.IsCompleted, "A busy clipboard retry must yield rather than block the caller.");
    Equal(42, task.GetAwaiter().GetResult());
    Equal(4, attempts);
    Equal(1, notifications);
}

static void BoundsClipboardRetries()
{
    Throws<InvalidOperationException>(() => ClipboardRetry.RunAsync(() => (false, 0), TimeSpan.FromMilliseconds(30)).GetAwaiter().GetResult(), "stayed busy");
    using var cancellation = new CancellationTokenSource();
    var task = ClipboardRetry.RunAsync(() => (false, 0), cancellationToken: cancellation.Token);
    cancellation.Cancel();
    try
    {
        task.GetAwaiter().GetResult();
        throw new InvalidOperationException("Expected clipboard retry cancellation.");
    }
    catch (OperationCanceledException)
    {
    }
}

static void ComparesSapValues()
{
    True(SapValueComparer.Matches(SapValueKind.Number, "297.54", "SGD 297.54"), "Currency prefix should be ignored.");
    True(SapValueComparer.Matches(SapValueKind.Number, "16.53", "16.530000"), "Trailing zeros should be ignored.");
    True(SapValueComparer.Matches(SapValueKind.Number, "0", "0.0"), "0 should equal 0.0.");
    True(SapValueComparer.Matches(SapValueKind.Number, "1,234.50", "SGD 1,234.50"), "Thousands separators should be ignored.");
    True(SapValueComparer.Matches(SapValueKind.Number, "-", "0.00"), "An accounting dash is zero.");
    True(SapValueComparer.Matches(SapValueKind.Number, "", "SGD 99.00"), "An empty Excel cell leaves SAP's value alone.");
    True(!SapValueComparer.Matches(SapValueKind.Number, "7.5", "SGD 7.60"), "7.5 must not equal 7.60.");
    True(!SapValueComparer.Matches(SapValueKind.Number, "abc", "abc"), "Text in a number column must not pass.");
    True(SapValueComparer.Matches(SapValueKind.Number, "0", ""), "SAP shows a zero Unit Price as a blank cell.");
    True(SapValueComparer.Matches(SapValueKind.Number, "0.00", " "), "A blank SAP amount is zero.");
    True(!SapValueComparer.Matches(SapValueKind.Number, "5", ""), "A blank SAP amount must not pass for a nonzero Excel value.");
    True(SapValueComparer.Matches(SapValueKind.Text, "o-hw", " O-HW "), "Text compares without case and outer spaces.");
    True(!SapValueComparer.Matches(SapValueKind.Text, "O-HW", "O-HQ"), "Different text must not pass.");
    True(SapValueComparer.Matches(SapValueKind.Choice, "tx7", "TX7"), "VAT codes compare without case.");
    Equal(-62d, SapValueComparer.ParseNumber("(62.00)"));
    Equal(-5d, SapValueComparer.ParseNumber("SGD -5.00"));
    Equal(15d, SapValueComparer.ParseNumber("15 %"));
    Equal(1500d, SapValueComparer.ParseNumber("1.5E+03"));
    Equal<double?>(null, SapValueComparer.ParseNumber(""));
}

static void PersistsSupplierChoices()
{
    var file = TempFile("supplier_choices.json");
    var store = new SupplierChoiceStore(file);
    store.Remember("  sin   hwa ", "VRSHD1-NT", "SIN HWA TRADING (Non-Trade)");

    var reloaded = new SupplierChoiceStore(file);
    var choice = reloaded.Find("SIN HWA");
    True(choice is not null, "The choice was not saved.");
    Equal("VRSHD1-NT", choice!.Code);
    Equal("sin hwa", choice.ExcelText);
    Equal(1, reloaded.All().Count);
    True(reloaded.Find("SIN HW") is null, "Only the same supplier text may reuse a choice.");

    True(reloaded.Forget("Sin Hwa"), "Forget should find the choice regardless of case.");
    True(!reloaded.Forget("Sin Hwa"), "A forgotten choice cannot be forgotten twice.");
    True(new SupplierChoiceStore(file).Find("SIN HWA") is null, "Forget was not saved.");
}

static void IgnoresDamagedSupplierChoices()
{
    var file = TempFile("supplier_choices.json");
    File.WriteAllText(file, "{ not json");
    var store = new SupplierChoiceStore(file);
    True(store.Find("SIN HWA") is null, "A damaged file must read as empty.");
    store.Remember("SIN HWA", "VRSHD1", "SIN HWA TRADING");
    Equal("VRSHD1", new SupplierChoiceStore(file).Find("SIN HWA")?.Code);
}

static void FillsInvoiceInOrder()
{
    var sap = StandardSap();
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    var progress = new ProgressLog<SapWriteProgress>();
    var result = WriterWith(sap, store, out _).Write(TwoRowInvoice(), progress);

    Equal(2, result.ItemRows);
    Equal("V-COL33", result.SupplierCode);
    Equal("COL33 PTE.LTD", result.SupplierName);
    Equal(SupplierSource.MatchedBySap, result.SupplierSource);
    Equal("20260803", sap.Header[ApInvoiceLayout.PostingDate]);
    Equal("COL26080630_F", sap.Header[ApInvoiceLayout.SupplierRef]);
    Equal("COL26080630_F", sap.Header[ApInvoiceLayout.Remarks]);
    Equal(3, sap.Rows.Count); // SAP keeps one empty row after the last item
    Equal("NTP", sap.Rows[1]["18"]);
    Equal(0, store.All().Count);
    True(progress.Items.All(item => !item.NeedsUser), "A unique supplier must not ask the user.");

    var expected = new[]
    {
        "set 54=COL33 PTE.LTD",
        "set 10=20260803",
        "set 14=COL26080630_F",
        "set 16=COL26080630_F",
        "cell 1/1=ITEM-1", "cell 1/2004=O-HW", "cell 1/11=15", "cell 1/14=7.5", "cell 1/24=S-HW",
        "cell 2/1=ITEM-2", "cell 2/2004=O-HW", "cell 2/11=2", "cell 2/21=20", "cell 2/14=10",
        "select 2/18=NTP", "cell 2/2002=D01", "cell 2/15=0", "cell 2/212=EA", "cell 2/24=S-HW"
    };
    True(sap.Operations.SequenceEqual(expected),
        $"Unexpected SAP writes:{Environment.NewLine}{string.Join(Environment.NewLine, sap.Operations)}");
    True(!sap.Operations.Any(operation => operation.StartsWith("set 1=", StringComparison.Ordinal)),
        "The helper must never press SAP's Add button.");
}

static void RefusesWrongWindow()
{
    var otherWindow = StandardSap();
    otherWindow.OtherWindow = new SapFormInfo("F_9", "133", ApInvoiceLayout.AddMode, "A/R Invoice");
    Throws<SapWriteException>(() => Writer(otherWindow, out _).Write(TwoRowInvoice()), "not an A/P Invoice");
    Equal(0, otherWindow.Operations.Count);

    var viewMode = StandardSap();
    viewMode.InvoiceMode = 1;
    Throws<SapWriteException>(() => Writer(viewMode, out _).Write(TwoRowInvoice()), "not a new document");
    Equal(0, viewMode.Operations.Count);
}

static void RefusesInvoiceWithData()
{
    var withRef = StandardSap();
    withRef.Header[ApInvoiceLayout.SupplierRef] = "OLD-REF";
    var withItem = StandardSap();
    withItem.Rows[0]["1"] = "ITEM-OLD";
    var withRows = StandardSap();
    withRows.Rows.Add(FakeSapUi.NewRow());
    var withSupplier = StandardSap();
    withSupplier.Header[ApInvoiceLayout.SupplierCode] = "V-COL33";

    foreach (var sap in new[] { withRef, withItem, withRows, withSupplier })
    {
        Throws<SapInvoiceHasDataException>(() => Writer(sap, out _).Write(TwoRowInvoice()), "already has data");
        Equal(0, sap.Operations.Count);
    }
}

static FakeSapUi SapWithOldData()
{
    var sap = StandardSap();
    sap.Header[ApInvoiceLayout.SupplierRef] = "OLD-REF";
    sap.Rows[0]["1"] = "ITEM-OLD";
    sap.Rows.Add(FakeSapUi.NewRow());
    return sap;
}

static void ClearsAndRefills()
{
    var asked = SapWithOldData();
    try
    {
        Writer(asked, out _).Write(TwoRowInvoice());
        throw new InvalidOperationException("Expected SapInvoiceHasDataException.");
    }
    catch (SapInvoiceHasDataException hasData)
    {
        Equal("Ref. No. OLD-REF, 1 item row(s)", hasData.Summary);
    }

    Equal(0, asked.Operations.Count);
    asked.AskBeforeDiscard = true;
    asked.WhileQuestionOpen = poll =>
    {
        if (poll == 2)
        {
            asked.AnswerQuestion(true);
        }
    };
    var progress = new ProgressLog<SapWriteProgress>();
    var result = Writer(asked, out _).Write(TwoRowInvoice(), progress, discardExisting: true);
    Equal(2, result.ItemRows);
    Equal("find mode", asked.Operations[0]);
    Equal("new document", asked.Operations[1]);
    Equal("set 54=COL33 PTE.LTD", asked.Operations[2]);
    Equal(ApInvoiceLayout.AddMode, asked.InvoiceMode);
    Equal("COL26080630_F", asked.Header[ApInvoiceLayout.SupplierRef]);
    Equal("ITEM-1", asked.Rows[0]["1"]);
    Equal(3, asked.Rows.Count);
    True(progress.Items.Any(item => item.NeedsUser), "The user should be told to answer SAP's question.");

    var silent = SapWithOldData();
    Equal(2, Writer(silent, out _).Write(TwoRowInvoice(), discardExisting: true).ItemRows);
    Equal("find mode", silent.Operations[0]);
    Equal("new document", silent.Operations[1]);
}

static void KeepsDataWhenSapAnswerIsNo()
{
    var sap = SapWithOldData();
    sap.AskBeforeDiscard = true;
    sap.WhileQuestionOpen = poll =>
    {
        if (poll == 2)
        {
            sap.AnswerQuestion(false);
        }
    };
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice(), discardExisting: true), "SAP kept the old data");
    True(sap.Operations.SequenceEqual(new[] { "find mode" }), "Nothing may be filled into the old data.");

    var ignored = SapWithOldData();
    ignored.FindKeepsData = true;
    Throws<SapWriteException>(() => Writer(ignored, out _).Write(TwoRowInvoice(), discardExisting: true), "SAP kept the old data");
    Equal(1, ignored.Operations.Count);

    // A moment when SAP cannot be read must not pass for an empty invoice.
    var unreadable = SapWithOldData();
    unreadable.FindKeepsData = true;
    unreadable.AfterFindMode = () => unreadable.FailValueReads = 1;
    Throws<SapWriteException>(() => Writer(unreadable, out _).Write(TwoRowInvoice(), discardExisting: true), "SAP kept the old data");
    Equal(1, unreadable.Operations.Count);
}

static void StopsWhenSapCannotClear()
{
    var sap = SapWithOldData();
    sap.FindDisabled = true;
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice(), discardExisting: true), "SAP could not clear this A/P Invoice");
    Equal("OLD-REF", sap.Header[ApInvoiceLayout.SupplierRef]);
    Equal(1, sap.Operations.Count);
}

static void StopsWhenSapStaysInFindMode()
{
    var sap = SapWithOldData();
    sap.NewDocumentDisabled = true;
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice(), discardExisting: true), "Ctrl+A");
    True(sap.Operations.SequenceEqual(new[] { "find mode", "new document" }), "Nothing may be filled in Find mode.");
    Equal(FakeSapUi.FindMode, sap.InvoiceMode);
}

static void NeverClearsSavedInvoice()
{
    var sap = SapWithOldData();
    sap.InvoiceMode = 1;
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice(), discardExisting: true), "not a new document");
    Equal(0, sap.Operations.Count);
}

static void ShowsHiddenColumn()
{
    var sap = StandardSap();
    sap.HiddenColumns.Add("2004");
    var result = Writer(sap, out var log).Write(TwoRowInvoice());
    Equal(2, result.ItemRows);
    Equal("show 2004", sap.Operations[0]);
    Equal("set 54=COL33 PTE.LTD", sap.Operations[1]);
    Equal("O-HW", sap.Rows[1]["2004"]);
    True(log.Any(line => line.Contains("was hidden on this PC", StringComparison.Ordinal)), "Showing a column should be logged.");
}

static void StopsAtUnshowableColumn()
{
    var sap = StandardSap();
    sap.HiddenColumns.Add("2004");
    sap.UnshowableColumns.Add("2004");
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice()), "hides Outlets/Location");
    True(sap.Operations.SequenceEqual(new[] { "show 2004" }), "Nothing may be filled when a needed column is hidden.");
}

static void IgnoresUnneededHiddenColumn()
{
    var sap = StandardSap();
    sap.HiddenColumns.Add("2002"); // Department: empty in this Excel row
    Equal(1, Writer(sap, out _).Write(ExampleInvoice()).ItemRows);
    True(!sap.Operations.Contains("show 2002"), "A column Excel does not fill must stay as the user set it.");
}

static void WaitsForSupplierPick()
{
    var sap = StandardSap();
    sap.WhileListOpen = poll =>
    {
        if (poll == 3)
        {
            sap.PickFromList(1);
        }
    };
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    var progress = new ProgressLog<SapWriteProgress>();
    var result = WriterWith(sap, store, out var log).Write(TwoRowInvoice("SIN HWA"), progress);

    Equal(SupplierSource.ChosenInSapList, result.SupplierSource);
    Equal("VRSHD1-NT", result.SupplierCode);
    Equal(1, sap.ListOpenedCount);
    Equal(1, progress.Items.Count(item => item.NeedsUser));
    Equal("VRSHD1-NT", store.Find("sin hwa")?.Code);
    Equal("20260803", sap.Header[ApInvoiceLayout.PostingDate]);
    True(log.Any(line => line.Contains("VRSHD1-NT | SIN HWA TRADING (Non-Trade)", StringComparison.Ordinal)),
        "SAP's list rows should be logged.");
}

static void UsesRememberedSupplier()
{
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    store.Remember("SIN HWA", "VRSHD1-NT", "SIN HWA TRADING (Non-Trade)");
    var sap = StandardSap();
    var result = WriterWith(sap, store, out _).Write(TwoRowInvoice("SIN HWA"));

    Equal(SupplierSource.Remembered, result.SupplierSource);
    Equal("VRSHD1-NT", sap.Header[ApInvoiceLayout.SupplierCode]);
    Equal("set 4=VRSHD1-NT", sap.Operations[0]);
    Equal(0, sap.ListOpenedCount);
}

static void StopsWhenListClosed()
{
    var sap = StandardSap();
    sap.WhileListOpen = poll =>
    {
        if (poll == 2)
        {
            sap.CloseList();
        }
    };
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    Throws<SapWriteException>(() => WriterWith(sap, store, out _).Write(TwoRowInvoice("SIN HWA")), "No supplier was chosen");
    Equal(string.Empty, sap.Header[ApInvoiceLayout.PostingDate]);
    Equal(0, store.All().Count);
}

static void StopsWhenNoSupplierMatches()
{
    var sap = StandardSap();
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice("NOBODY TRADING")), "SAP did not fill a supplier");
    Equal(1, sap.Operations.Count);
    Equal(string.Empty, sap.Header[ApInvoiceLayout.PostingDate]);
}

static void StopsAfterPickTimeout()
{
    var sap = StandardSap();
    var log = new List<string>();
    var writer = new SapInvoiceWriter(sap, new SupplierChoiceStore(TempFile("supplier_choices.json")), new SapWriterOptions
    {
        Sleep = (_, token) => token.ThrowIfCancellationRequested(),
        SupplierPickTimeout = TimeSpan.FromSeconds(1),
        Log = log.Add
    });
    Throws<SapWriteException>(() => writer.Write(TwoRowInvoice("SIN HWA")), "No supplier was chosen in SAP's list within");
    Equal(string.Empty, sap.Header[ApInvoiceLayout.PostingDate]);
}

static void CancelsDuringSupplierPick()
{
    using var cancellation = new CancellationTokenSource();
    var sap = StandardSap();
    sap.WhileListOpen = poll =>
    {
        if (poll == 2)
        {
            cancellation.Cancel();
        }
    };
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    try
    {
        WriterWith(sap, store, out _).Write(TwoRowInvoice("SIN HWA"), cancellationToken: cancellation.Token);
        throw new InvalidOperationException("Expected cancellation.");
    }
    catch (OperationCanceledException)
    {
    }

    Equal(string.Empty, sap.Header[ApInvoiceLayout.PostingDate]);
    Equal(0, store.All().Count);
}

static void WaitsThroughBriefSapErrors()
{
    var sap = StandardSap();
    sap.WhileListOpen = poll =>
    {
        if (poll == 2)
        {
            sap.PickFromList(0);
            sap.FailActiveFormReads = 3;
        }
    };
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    var result = WriterWith(sap, store, out var log).Write(TwoRowInvoice("SIN HWA"));

    Equal(SupplierSource.ChosenInSapList, result.SupplierSource);
    Equal("VRSHD1", store.Find("SIN HWA")?.Code);
    Equal(1, log.Count(line => line.Contains("did not answer", StringComparison.Ordinal)));
}

static void ForgetsRejectedRememberedSupplier()
{
    var store = new SupplierChoiceStore(TempFile("supplier_choices.json"));
    store.Remember("SIN HWA", "OLDCODE", "SIN HWA (closed)");
    var sap = StandardSap();
    sap.WhileListOpen = poll =>
    {
        if (poll == 2)
        {
            sap.CloseList();
        }
    };
    Throws<SapWriteException>(() => WriterWith(sap, store, out _).Write(TwoRowInvoice("SIN HWA")),
        "remembered supplier OLDCODE was not accepted by SAP and has been forgotten");
    Equal("set 4=OLDCODE", sap.Operations[0]);
    True(store.Find("SIN HWA") is null, "The rejected code must be forgotten.");
    Equal(string.Empty, sap.Header[ApInvoiceLayout.PostingDate]);
}

static void ContinuesWhenChoiceCannotBeSaved()
{
    var file = TempFile("supplier_choices.json");
    Directory.CreateDirectory(file + ".tmp"); // the store writes here first, so saving fails
    var sap = StandardSap();
    sap.WhileListOpen = poll =>
    {
        if (poll == 2)
        {
            sap.PickFromList(1);
        }
    };
    var result = WriterWith(sap, new SupplierChoiceStore(file), out var log).Write(TwoRowInvoice("SIN HWA"));

    Equal(2, result.ItemRows);
    Equal("VRSHD1-NT", result.SupplierCode);
    True(log.Any(line => line.Contains("could not be saved", StringComparison.Ordinal)),
        "The failed save should be logged.");
    True(new SupplierChoiceStore(file).Find("SIN HWA") is null, "Nothing should have been saved.");
}

static void StopsAtUnexpectedWindow()
{
    var sap = StandardSap();
    sap.AfterCellWrite = (row, column) =>
    {
        if (row == 2 && column == "11")
        {
            sap.OtherWindow = new SapFormInfo("F_9", "0", 1, "System Message");
        }
    };
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice()), "SAP opened \"System Message\"");
    Equal("cell 2/11=2", sap.Operations[^1]);
}

static void AcceptsBlankZeroPrice()
{
    var sap = StandardSap();
    sap.ShowCell = (row, column, shown) => column == "14" && shown == "SGD 0.00" ? string.Empty : shown;
    var invoice = new ExcelClipboardParser().Parse(
        Row("COL33 PTE.LTD", "03-08-2026", "COL26080630_F", "ITEM-1", "O-HW", "3", "", "0", "TX7", "", "", "", "S-HW"));
    var result = Writer(sap, out _).Write(invoice);
    Equal(1, result.ItemRows);
    Equal(string.Empty, sap.Rows[0]["14"]);
}

static void StopsAtItemMismatch()
{
    var sap = StandardSap();
    sap.ShowCell = (row, column, shown) => row == 1 && column == "14" ? "SGD 7.60" : shown;
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice()),
        "Unit Price: SAP \"SGD 7.60\", Excel \"7.5\"");
    True(!sap.Operations.Any(operation => operation.StartsWith("cell 2/", StringComparison.Ordinal)),
        "Row 2 must not be touched after row 1 failed its check.");
}

static void StopsAtHeaderMismatch()
{
    var sap = StandardSap();
    sap.ShowHeader = (item, value) => item == ApInvoiceLayout.PostingDate ? "20260804" : value;
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice()), "Posting Date shows \"20260804\"");
    Equal(string.Empty, sap.Header[ApInvoiceLayout.SupplierRef]);
}

static void StopsAtRejectedVatCode()
{
    var sap = StandardSap();
    var invoice = new ExcelClipboardParser().Parse(
        Row("COL33 PTE.LTD", "03-08-2026", "COL26080630_F", "ITEM-1", "O-HW", "1", "", "5", "XX9", "", "", "", "S-HW"));
    Throws<SapWriteException>(() => Writer(sap, out _).Write(invoice), "VAT Code \"XX9\"");
    Equal("select 1/18=XX9", sap.Operations[^1]);
}

static void StopsWhenNoNewRow()
{
    var sap = StandardSap();
    sap.AddRowAfterItemNo = false;
    Throws<SapWriteException>(() => Writer(sap, out _).Write(TwoRowInvoice()), "SAP did not add item row 2");
}

static FakeSapUi StandardSap()
{
    var sap = new FakeSapUi();
    sap.Suppliers.Add(new FakeSapUi.Supplier("V-COL33", "COL33 PTE.LTD"));
    sap.Suppliers.Add(new FakeSapUi.Supplier("VRSHD1", "SIN HWA TRADING"));
    sap.Suppliers.Add(new FakeSapUi.Supplier("VRSHD1-NT", "SIN HWA TRADING (Non-Trade)"));
    return sap;
}

static SapInvoiceWriter Writer(FakeSapUi sap, out List<string> log) =>
    WriterWith(sap, new SupplierChoiceStore(TempFile("supplier_choices.json")), out log);

static SapInvoiceWriter WriterWith(FakeSapUi sap, SupplierChoiceStore store, out List<string> log)
{
    var lines = new List<string>();
    log = lines;
    return new SapInvoiceWriter(sap, store, new SapWriterOptions
    {
        Sleep = (_, token) => token.ThrowIfCancellationRequested(),
        Log = lines.Add
    });
}

static InvoiceClipboardData TwoRowInvoice(string supplier = "COL33 PTE.LTD") => new ExcelClipboardParser().Parse(
    Row(supplier, "03-08-2026", "COL26080630_F", "ITEM-1", "O-HW", "15", "", "7.5", "TX7", "", "", "", "S-HW") + "\r\n" +
    Row(supplier, "03-08-2026", "COL26080630_F", "ITEM-2", "O-HW", "2", "20", "10", "NTP", "D01", "0", "EA", "S-HW"));

static string TempFile(string name)
{
    var directory = Path.Combine(
        Environment.GetEnvironmentVariable("SAP_B1_EXCEL_HELPER_DATA_DIR") ?? Path.GetTempPath(),
        Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(directory);
    return Path.Combine(directory, name);
}

static InvoiceClipboardData ExampleInvoice() => new ExcelClipboardParser().Parse(
    Row("COL33 PTE.LTD", "03-08-2026", "COL26080630_F", "ITEM-1", "O-HW", "15", "", "7.5", "TX7", "", "", "", "S-HW"));

static string Row(params string[] cells)
{
    Equal(13, cells.Length);
    return string.Join('\t', cells);
}

static void Equal<T>(T expected, T actual)
{
    if (!EqualityComparer<T>.Default.Equals(expected, actual))
    {
        throw new InvalidOperationException($"Expected '{expected}', got '{actual}'.");
    }
}

static void True(bool value, string message)
{
    if (!value)
    {
        throw new InvalidOperationException(message);
    }
}

static void Throws<TException>(Action action, string expectedMessage) where TException : Exception
{
    try
    {
        action();
    }
    catch (TException exception) when (exception.Message.Contains(expectedMessage, StringComparison.Ordinal))
    {
        return;
    }

    throw new InvalidOperationException($"Expected {typeof(TException).Name} containing '{expectedMessage}'.");
}
