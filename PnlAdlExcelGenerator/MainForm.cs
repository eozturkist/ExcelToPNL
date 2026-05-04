using System.ComponentModel;

namespace PnlAdlExcelGenerator;

public sealed class MainForm : Form
{
    private readonly TextBox _txtExcel = new() { ReadOnly = true, Dock = DockStyle.Fill };
    private readonly Button _btnBrowse = new() { Text = "Browse Excel...", Dock = DockStyle.Fill };
    private readonly ComboBox _cmbWorksheet = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Enabled = false };
    private readonly Button _btnLoadSheet = new() { Text = "Load Worksheet", Dock = DockStyle.Fill, Enabled = false };
    private readonly Button _btnGenerate = new() { Text = "Generate Preview", Dock = DockStyle.Fill };
    private readonly Button _btnSave = new() { Text = "Save Output...", Dock = DockStyle.Fill };
    private readonly ComboBox _cmbType = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
    private readonly TextBox _txtFlight = new() { Dock = DockStyle.Fill };
    private readonly DateTimePicker _dtFlight = new() { Format = DateTimePickerFormat.Custom, CustomFormat = "ddMMMyy", Dock = DockStyle.Fill };
    private readonly TextBox _txtAirport = new() { Text = "CKY", Dock = DockStyle.Fill };
    private readonly NumericUpDown _numPartSize = new() { Minimum = 0, Maximum = 999, Value = 0, Dock = DockStyle.Fill };
    private readonly CheckBox _chkSeq = new() { Text = "Legacy option - not used in accepted format", Enabled = false, AutoSize = true };
    private readonly CheckBox _chkDocs = new() { Text = "Add .R/DOCS HK1 passport lines", Checked = true, AutoSize = true };
    private readonly DataGridView _grid = new() { ReadOnly = true, AllowUserToAddRows = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells, Dock = DockStyle.Fill };
    private readonly TextBox _txtOutput = new() { Multiline = true, ScrollBars = ScrollBars.Both, WordWrap = false, Font = new Font("Consolas", 10), Dock = DockStyle.Fill };
    private readonly Label _lblStatus = new() { AutoSize = true };

    private string? _selectedExcelFile;
    private ExcelReadResult? _readResult;

    public MainForm()
    {
        Text = "PNL / ADL Generator from Excel";
        MinimumSize = new Size(1050, 720);
        Width = 1220;
        Height = 800;
        StartPosition = FormStartPosition.CenterScreen;

        _cmbType.Items.AddRange(new object[] { "PNL", "ADL" });
        _cmbType.SelectedIndex = 0;

        BuildLayout();
        WireEvents();
    }

    private void BuildLayout()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(10) };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 150));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
        Controls.Add(root);

        var topPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
        topPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
        topPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
        root.Controls.Add(topPanel, 0, 0);

        var fileGroup = new GroupBox { Text = "Workbook and Worksheet", Dock = DockStyle.Fill, Padding = new Padding(10) };
        var filePanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 2 };
        filePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 95));
        filePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        filePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 135));
        filePanel.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        filePanel.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
        filePanel.Controls.Add(CreateLabel("Excel file"), 0, 0);
        filePanel.Controls.Add(_txtExcel, 1, 0);
        filePanel.Controls.Add(_btnBrowse, 2, 0);
        filePanel.Controls.Add(CreateLabel("Worksheet"), 0, 1);
        filePanel.Controls.Add(_cmbWorksheet, 1, 1);
        filePanel.Controls.Add(_btnLoadSheet, 2, 1);
        fileGroup.Controls.Add(filePanel);
        topPanel.Controls.Add(fileGroup, 0, 0);

        var optionsGroup = new GroupBox { Text = "Message Options", Dock = DockStyle.Fill, Padding = new Padding(10) };
        var options = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 6, RowCount = 3 };
        for (var i = 0; i < 6; i++) options.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 16.66f));
        options.RowStyles.Add(new RowStyle(SizeType.Percent, 34));
        options.RowStyles.Add(new RowStyle(SizeType.Percent, 33));
        options.RowStyles.Add(new RowStyle(SizeType.Percent, 33));
        options.Controls.Add(CreateLabel("Type"), 0, 0); options.Controls.Add(_cmbType, 1, 0);
        options.Controls.Add(CreateLabel("Flight"), 2, 0); options.Controls.Add(_txtFlight, 3, 0);
        options.Controls.Add(CreateLabel("Date"), 4, 0); options.Controls.Add(_dtFlight, 5, 0);
        options.Controls.Add(CreateLabel("Airport"), 0, 1); options.Controls.Add(_txtAirport, 1, 1);
        options.Controls.Add(CreateLabel("Part size"), 2, 1); options.Controls.Add(_numPartSize, 3, 1);
        options.Controls.Add(_chkDocs, 4, 1); options.SetColumnSpan(_chkDocs, 2);
        options.Controls.Add(_chkSeq, 0, 2); options.SetColumnSpan(_chkSeq, 3);
        options.Controls.Add(_btnGenerate, 3, 2); options.SetColumnSpan(_btnGenerate, 2);
        options.Controls.Add(_btnSave, 5, 2);
        optionsGroup.Controls.Add(options);
        topPanel.Controls.Add(optionsGroup, 1, 0);

        var gridGroup = new GroupBox { Text = "Passenger Preview", Dock = DockStyle.Fill, Padding = new Padding(10) };
        gridGroup.Controls.Add(_grid);
        root.Controls.Add(gridGroup, 0, 1);

        var outputGroup = new GroupBox { Text = "Generated PNL / ADL Output", Dock = DockStyle.Fill, Padding = new Padding(10) };
        outputGroup.Controls.Add(_txtOutput);
        root.Controls.Add(outputGroup, 0, 2);

        var statusStrip = new StatusStrip();
        var host = new ToolStripControlHost(_lblStatus) { TextAlign = ContentAlignment.MiddleLeft, AutoSize = false, Width = 900 };
        statusStrip.Items.Add(host);
        Controls.Add(statusStrip);
    }

    private static Label CreateLabel(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Anchor = AnchorStyles.Left,
        TextAlign = ContentAlignment.MiddleLeft
    };

    private void WireEvents()
    {
        _btnBrowse.Click += (_, _) => BrowseExcel();
        _btnLoadSheet.Click += (_, _) => LoadSelectedWorksheet();
        _cmbWorksheet.SelectedIndexChanged += (_, _) =>
        {
            if (_cmbWorksheet.Enabled && _cmbWorksheet.SelectedItem != null)
                LoadSelectedWorksheet();
        };
        _btnGenerate.Click += (_, _) => Generate();
        _btnSave.Click += (_, _) => SaveOutput();
    }

    private void BrowseExcel()
    {
        using var dialog = new OpenFileDialog
        {
            Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*",
            Title = "Select passenger Excel file"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        try
        {
            _selectedExcelFile = dialog.FileName;
            _txtExcel.Text = dialog.FileName;
            _cmbWorksheet.Items.Clear();

            var worksheetNames = ExcelPassengerReader.GetWorksheetNames(dialog.FileName);
            foreach (var worksheetName in worksheetNames)
                _cmbWorksheet.Items.Add(worksheetName);

            _cmbWorksheet.Enabled = worksheetNames.Count > 0;
            _btnLoadSheet.Enabled = worksheetNames.Count > 0;

            if (worksheetNames.Count == 0)
                throw new InvalidOperationException("The selected workbook does not contain any worksheet.");

            _cmbWorksheet.SelectedIndex = 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Excel Read Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void LoadSelectedWorksheet()
    {
        if (string.IsNullOrWhiteSpace(_selectedExcelFile) || _cmbWorksheet.SelectedItem == null)
            return;

        try
        {
            var worksheetName = _cmbWorksheet.SelectedItem.ToString();
            _readResult = ExcelPassengerReader.Read(_selectedExcelFile, worksheetName);
            _grid.DataSource = new BindingList<Passenger>(_readResult.Passengers);

            if (!string.IsNullOrWhiteSpace(_readResult.DetectedFlightNo))
                _txtFlight.Text = _readResult.DetectedFlightNo;
            if (_readResult.DetectedFlightDate.HasValue)
                _dtFlight.Value = _readResult.DetectedFlightDate.Value;

            _lblStatus.Text = $"Loaded {_readResult.Passengers.Count} passengers from worksheet '{_readResult.SheetName}'.";
            Generate();
        }
        catch (Exception ex)
        {
            _readResult = null;
            _grid.DataSource = null;
            _txtOutput.Clear();
            _lblStatus.Text = "Worksheet could not be loaded.";
            MessageBox.Show(this, ex.Message, "Worksheet Read Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void Generate()
    {
        if (_readResult == null)
        {
            MessageBox.Show(this, "Please select an Excel file and worksheet first.", "Missing Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            var options = new PnlAdlOptions
            {
                MessageType = _cmbType.Text,
                FlightNumber = _txtFlight.Text,
                FlightDate = _dtFlight.Value.Date,
                AirportCode = _txtAirport.Text.Trim(),
                MaxPassengersPerPart = (int)_numPartSize.Value,
                IncludePassengerNumber = _chkSeq.Checked,
                IncludeDocsLine = _chkDocs.Checked
            };

            if (string.IsNullOrWhiteSpace(options.FlightNumber)) throw new InvalidOperationException("Flight number is required.");
            if (string.IsNullOrWhiteSpace(options.AirportCode)) throw new InvalidOperationException("Airport code is required.");

            _txtOutput.Text = PnlAdlBuilder.Build(_readResult.Passengers, options);
            _lblStatus.Text = $"Generated {options.MessageType} for {_readResult.Passengers.Count} passengers from worksheet '{_readResult.SheetName}'.";
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Generate Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void SaveOutput()
    {
        if (string.IsNullOrWhiteSpace(_txtOutput.Text))
        {
            Generate();
            if (string.IsNullOrWhiteSpace(_txtOutput.Text)) return;
        }

        var type = _cmbType.Text;
        var flight = string.IsNullOrWhiteSpace(_txtFlight.Text) ? "FLIGHT" : _txtFlight.Text.Trim().Replace(" ", "");
        using var saveDialog = new SaveFileDialog
        {
            Filter = "Text files (*.txt)|*.txt|All files (*.*)|*.*",
            FileName = $"{type}_{flight}_{_dtFlight.Value:ddMMMyy}.txt"
        };

        if (saveDialog.ShowDialog(this) == DialogResult.OK)
        {
            File.WriteAllText(saveDialog.FileName, _txtOutput.Text);
            _lblStatus.Text = $"Saved: {saveDialog.FileName}";
        }
    }
}
