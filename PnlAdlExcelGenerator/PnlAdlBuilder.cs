using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace PnlAdlExcelGenerator;

public sealed class PnlAdlOptions
{
    public string MessageType { get; set; } = "PNL";
    public string FlightNumber { get; set; } = string.Empty;
    public DateTime FlightDate { get; set; } = DateTime.Today;
    public string AirportCode { get; set; } = "CKY";
    public int MaxPassengersPerPart { get; set; } = 0;
    public bool IncludePassengerNumber { get; set; }
    public bool IncludeDocsLine { get; set; } = true;

    // The accepted sample contains a summary line like -MED309Y.
    // MED and Y are kept configurable in code in case another airline/host expects a different value.
    public string SummaryLinePrefix { get; set; } = "MED";
    public string BookingClass { get; set; } = "Y";
    public bool AlwaysAddPartNumber { get; set; } = true;
}

public static class PnlAdlBuilder
{
    public static string Build(IEnumerable<Passenger> passengers, PnlAdlOptions options)
    {
        var paxList = passengers.ToList();
        if (paxList.Count == 0) throw new InvalidOperationException("No passenger found in the Excel file.");

        var chunkSize = options.MaxPassengersPerPart <= 0 ? paxList.Count : options.MaxPassengersPerPart;
        var chunks = paxList.Chunk(chunkSize).ToList();
        var sb = new StringBuilder();

        for (var i = 0; i < chunks.Count; i++)
        {
            if (i > 0) sb.AppendLine();

            var partPassengers = chunks[i].ToList();
            sb.AppendLine(options.MessageType.ToUpperInvariant());

            var header = $"{NormalizeFlight(options.FlightNumber)}/{options.FlightDate.ToString("ddMMM", CultureInfo.InvariantCulture)} {options.AirportCode.ToUpperInvariant()}".ToUpperInvariant();
            if (options.AlwaysAddPartNumber || chunks.Count > 1)
                header += $" PART{i + 1}";
            sb.AppendLine(header);

            // Example: -MED309Y
            sb.AppendLine($"-{SafeCode(options.SummaryLinePrefix)}{partPassengers.Count}{SafeCode(options.BookingClass)}");
            int pindex = 1;
            foreach (var p in partPassengers)
            {
                // Accepted sample format:                
                sb.AppendLine($"1{CleanName(p.LastName)}/{CleanName(p.FirstName)}{NormalizeTitle(p.Title)}");
                sb.AppendLine($".L/PNR{pindex.ToString("D3")}");
                if (options.IncludeDocsLine && !string.IsNullOrWhiteSpace(p.PassportNumber))
                {
                    sb.AppendLine(BuildDocsLine(p));
                }
                pindex++;
            }

            sb.AppendLine($"END{options.MessageType.ToUpperInvariant()}");
        }

        return sb.ToString();
    }

    private static string BuildDocsLine(Passenger p)
    {
               
        var dob = p.DateOfBirth?.ToString("ddMMMyy", CultureInfo.InvariantCulture).ToUpperInvariant() ?? string.Empty;
        var gender = SafeCode(p.Gender);
        var passport = SafeCode(p.PassportNumber);
        var issuerCountry = SafeCode(p.PassportIssueCountry);
        var nationaliy = SafeCode(p.PassportNationality);
        var expiry = p.PassportExpiryDate?.ToString("ddMMMyy", CultureInfo.InvariantCulture).ToUpperInvariant() ?? string.Empty;

        var lastName = CleanName(string.IsNullOrWhiteSpace(p.PassportLastName) ? p.LastName : p.PassportLastName);
        var firstName = CleanName(string.IsNullOrWhiteSpace(p.PassportFirstName) ? p.FirstName : p.PassportFirstName);

        // normalize countries
        issuerCountry = CountryCodeCatalog.GetAlpha3Code(issuerCountry)??issuerCountry;
        nationaliy = CountryCodeCatalog.GetAlpha3Code(nationaliy)??nationaliy;

        return $".R/DOCS HK1 /P/{issuerCountry}/{passport}/{nationaliy}/{dob}/{gender}/{expiry}/{lastName}/{firstName}///";
    }

    private static string NormalizeFlight(string value)
    {
        return Regex.Replace(value ?? string.Empty, @"\s+", string.Empty).ToUpperInvariant();
    }

    private static string CleanName(string? value)
    {
        value ??= string.Empty;
        value = value.Trim().ToUpperInvariant();
        value = Regex.Replace(value, @"[\r\n\t]+", " ");
        value = Regex.Replace(value, @"\s+", " ");
        value = value.Replace("/", " ").Replace("-", " ").Replace("'", "");
        return ToAsciiUpper(value.Trim());
    }

    private static string NormalizeTitle(string? title)
    {
        var clean = SafeCode(title);
        return clean switch
        {
            "MRS" => "MRS",
            "MS" => "MS",
            "MISS" => "MISS",
            "MADAM" => "MRS",
            _ => clean
        };
    }

    private static string SafeCode(string? value)
    {
        value ??= string.Empty;
        return Regex.Replace(value.Trim().ToUpperInvariant(), @"[^A-Z0-9]", string.Empty);
    }



    public static string ToAsciiUpper(string input)
    {
        if (string.IsNullOrWhiteSpace(input))
            return string.Empty;

        // Normalize and remove accents/diacritics
        string normalized = input.Normalize(NormalizationForm.FormD);
        StringBuilder sb = new StringBuilder();

        foreach (char c in normalized)
        {
            UnicodeCategory uc = CharUnicodeInfo.GetUnicodeCategory(c);

            // Skip accent marks
            if (uc != UnicodeCategory.NonSpacingMark)
            {
                // Keep only basic ASCII letters, numbers, spaces, slash, dash
                if (c <= 127)
                {
                    sb.Append(c);
                }
                else
                {
                    // Optional replacements for special chars not handled well
                    switch (c)
                    {
                        case 'ß': sb.Append("SS"); break;
                        case 'Æ': case 'æ': sb.Append("AE"); break;
                        case 'Ø': case 'ø': sb.Append("O"); break;
                        default: break;
                    }
                }
            }
        }

        return sb.ToString()
                 .Normalize(NormalizationForm.FormC)
                 .ToUpperInvariant()
                 .Trim();
    }
}
