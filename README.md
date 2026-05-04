# PNL / ADL Excel Generator

Windows Forms project for generating PNL or ADL text messages from the attached Excel format.

## Requirements

- Visual Studio 2022
- .NET 8 SDK
- Internet access during first build, because NuGet restores the `ClosedXML` package

## How to use

1. Open `PnlAdlExcelGenerator.sln` in Visual Studio.
2. Restore NuGet packages if Visual Studio does not do it automatically.
3. Run the project.
4. Select the Excel workbook.
5. Select the worksheet from the **Worksheet** dropdown. The first worksheet is loaded automatically after selecting the workbook.
6. Confirm or change message type, flight number, flight date, airport code and part size.
7. Click **Generate Preview**.
8. Click **Save Output...** to save the generated text file.

## Supported Excel layout

The application lets you select the worksheet inside the selected workbook, then detects the passenger header row automatically. It expects these columns:

- N°
- Last Name
- First Name and Middle Name
- Title
- PTC
- Gender
- Date of Birth
- Passport Last Name
- Passport First Name
- Passport Number
- Passport Nationality
- Passport Issue Country
- Passport Expiry Date

## Generated PNL/ADL format

The generated format has been updated to match the accepted sample:

```text

```

Rules applied:

- Header always includes `PART1`, even if there is only one part.
- Summary line is generated as `-MED{passenger-count}Y`.
- Passenger line starts with `1` and appends title directly after first name.

