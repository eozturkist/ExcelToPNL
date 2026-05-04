using ClosedXML.Excel;
using System.Globalization;
using System.Text.RegularExpressions;

namespace PnlAdlExcelGenerator;

public sealed class ExcelReadResult
{
    public string SheetName { get; init; } = string.Empty;
    public string? DetectedFlightNo { get; set; }
    public DateTime? DetectedFlightDate { get; set; }
    public List<Passenger> Passengers { get; } = new();
}

public static class ExcelPassengerReader
{
    public static List<string> GetWorksheetNames(string filePath)
    {
        using var wb = new XLWorkbook(filePath);
        return wb.Worksheets.Select(ws => ws.Name).ToList();
    }

    public static ExcelReadResult Read(string filePath, string? worksheetName = null)
    {
        using var wb = new XLWorkbook(filePath);
        var ws = string.IsNullOrWhiteSpace(worksheetName)
            ? wb.Worksheets.First()
            : wb.Worksheet(worksheetName);

        var result = new ExcelReadResult { SheetName = ws.Name };

        DetectFlightInfo(ws, result);

        var headerRow = FindHeaderRow(ws);
        if (headerRow == null)
            throw new InvalidOperationException($"Could not find the passenger header row in worksheet '{ws.Name}'. Expected columns: Last Name, First Name and Middle Name, Passport Number.");

        var columns = BuildHeaderMap(ws, headerRow.Value);
        int row = headerRow.Value + 1;
        var lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;

        while (row <= lastRow)
        {
            var seqText = GetCellText(ws, row, columns, "N°");
            var lastName = GetCellText(ws, row, columns, "Last Name");
            var firstName = GetCellText(ws, row, columns, "First Name and Middle Name");
            var passportNo = GetCellText(ws, row, columns, "Passport Number");

            if (string.IsNullOrWhiteSpace(seqText) && string.IsNullOrWhiteSpace(lastName) && string.IsNullOrWhiteSpace(firstName) && string.IsNullOrWhiteSpace(passportNo))
            {
                row++;
                continue;
            }

            if (!int.TryParse(seqText, out var seq))
                seq = result.Passengers.Count + 1;

            result.Passengers.Add(new Passenger
            {
                SequenceNo = seq,
                LastName = lastName,
                FirstName = firstName,
                Title = GetCellText(ws, row, columns, "Title"),
                Ptc = GetCellText(ws, row, columns, "PTC"),
                Gender = GetCellText(ws, row, columns, "Gender"),
                DateOfBirth = GetDate(ws, row, columns, "Date of Birth"),
                PassportLastName = GetCellText(ws, row, columns, "Passport Last Name"),
                PassportFirstName = GetCellText(ws, row, columns, "Passport First Name"),
                PassportNumber = passportNo,
                PassportNationality = GetCellText(ws, row, columns, "Passport Nationality"),
                PassportIssueCountry = GetCellText(ws, row, columns, "Passport Issue Country"),
                PassportExpiryDate = GetDate(ws, row, columns, "Passport Expiry Date")
            });

            row++;
        }

        return result;
    }

    private static int? FindHeaderRow(IXLWorksheet ws)
    {
        var lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        var lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
        for (var r = 1; r <= lastRow; r++)
        {
            var rowValues = Enumerable.Range(1, lastCol).Select(c => ws.Cell(r, c).GetString().Trim()).ToList();
            if (rowValues.Any(v => v.Equals("Last Name", StringComparison.OrdinalIgnoreCase)) &&
                rowValues.Any(v => v.Equals("First Name and Middle Name", StringComparison.OrdinalIgnoreCase)) &&
                rowValues.Any(v => v.Equals("Passport Number", StringComparison.OrdinalIgnoreCase)))
            {
                return r;
            }
        }
        return null;
    }

    private static Dictionary<string, int> BuildHeaderMap(IXLWorksheet ws, int headerRow)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
        for (var c = 1; c <= lastCol; c++)
        {
            var header = ws.Cell(headerRow, c).GetString().Trim();
            if (!string.IsNullOrWhiteSpace(header) && !map.ContainsKey(header))
                map[header] = c;
        }
        return map;
    }

    private static string GetCellText(IXLWorksheet ws, int row, Dictionary<string, int> columns, string columnName)
    {
        if (!columns.TryGetValue(columnName, out var col)) return string.Empty;
        var cell = ws.Cell(row, col);
        return cell.GetFormattedString().Trim();
    }

    private static DateTime? GetDate(IXLWorksheet ws, int row, Dictionary<string, int> columns, string columnName)
    {
        if (!columns.TryGetValue(columnName, out var col)) return null;
        var cell = ws.Cell(row, col);
        if (cell.TryGetValue<DateTime>(out var dt)) return dt.Date;
        var text = cell.GetFormattedString().Trim();
        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var oa))
            return DateTime.FromOADate(oa).Date;
        if (DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt))
            return dt.Date;
        if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
            return dt.Date;
        return null;
    }

    private static void DetectFlightInfo(IXLWorksheet ws, ExcelReadResult result)
    {
        var lastRow = Math.Min(ws.LastRowUsed()?.RowNumber() ?? 0, 20);
        var lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
        var flightRegex = new Regex(@"\b([A-Z0-9]{2,3})\s*[- ]?\s*(\d{1,5})\b", RegexOptions.IgnoreCase);
        var dateRegex = new Regex(@"\b(\d{1,2}/\d{1,2}/\d{4})\b");

        for (var r = 1; r <= lastRow; r++)
        for (var c = 1; c <= lastCol; c++)
        {
            var text = ws.Cell(r, c).GetFormattedString().Trim();
            if (string.IsNullOrWhiteSpace(text)) continue;

            if (text.Contains("VOL", StringComparison.OrdinalIgnoreCase))
            {
                var match = flightRegex.Match(text);
                if (match.Success)
                    result.DetectedFlightNo = (match.Groups[1].Value + match.Groups[2].Value).ToUpperInvariant();
            }

            var dateMatch = dateRegex.Match(text);
            if (dateMatch.Success && DateTime.TryParseExact(dateMatch.Value, "d/M/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
                result.DetectedFlightDate = date.Date;
        }
    }
}
