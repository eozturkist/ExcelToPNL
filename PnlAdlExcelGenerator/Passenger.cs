namespace PnlAdlExcelGenerator;

public sealed class Passenger
{
    public int SequenceNo { get; set; }
    public string LastName { get; set; } = string.Empty;
    public string FirstName { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string Ptc { get; set; } = string.Empty;
    public string Gender { get; set; } = string.Empty;
    public DateTime? DateOfBirth { get; set; }
    public string PassportLastName { get; set; } = string.Empty;
    public string PassportFirstName { get; set; } = string.Empty;
    public string PassportNumber { get; set; } = string.Empty;
    public string PassportNationality { get; set; } = string.Empty;
    public string PassportIssueCountry { get; set; } = string.Empty;
    public DateTime? PassportExpiryDate { get; set; }
}
