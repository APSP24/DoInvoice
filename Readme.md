# DoInvoice (Bulk Receipt Generator)

A lightweight Windows desktop utility for generating printable receipt PDFs in bulk directly from an Excel spreadsheet.

- **App Name:** DoInvoice (Bulk Receipt Generator)
- **Developer / Copyright:** APSP24
- **Initial Release:** May 2, 2014
- **Platform:** Windows Desktop Application (.exe)
- **Contact:** https://apsp24.net/sw/mail

> [!NOTE]
> **About Japanese Receipt (Ryoshusho) Formatting & Invoice System:**
> - Specifically designed to match standard Japanese business receipt conventions (Ryoshusho), including fields for recipient name (*Atena*), description (*Tadashigaki*), tax breakdown, and revenue stamp (*Inshi*) space.
> - Supports both formats compliant with **Japan's Qualified Invoice System (Invoice System / *Tekikaku Seikyusho*)**—including registration number (*Touroku Bango*) and consumption tax rate breakdowns (10% / 8%)—and traditional non-invoice formats.
> - Please note that the application UI and generated receipt templates are currently available in Japanese only.

## System Requirements

- **OS:** Windows 11 or Windows 10
- **Runtime:** Microsoft .NET Framework 4.8
- **Software:** Microsoft Excel (must be installed locally)

## Who Is This For?

- Anyone looking for a quick and easy way to print receipts in bulk.
- Businesses and individuals who need receipts compliant with Japan's Qualified Invoice System (Invoice System).
- Users who prefer standard, non-invoice-compliant receipt formats.

## Key Features

- **Clean & Intuitive:** Simple, straightforward interface with zero learning curve.
- **No Installation Required:** Ready to run without an installer.
- **Registry-Free:** Leaves no footprint in the Windows Registry.
- **Fully Portable:** Run it straight from a USB flash drive or any portable storage.

## How to Use

1. Launch `DoInvoice.exe`.
2. Load your data by entering the file path to the included `Data.xlsx` template:
> [!TIP]
> - Double-click the input field to browse for the file.
> - Or simply drag and drop `Data.xlsx` directly into the box.
3. Click the **"PDF"** or **"Print"** button.
4. Your generated receipt PDFs will be saved to an `Output` folder automatically created in the same directory as the app.
5. When finished, click the **"×"** button in the top-right corner to exit.

## Installation

Simply extract and move the `DoInvoice` folder anywhere on your PC or USB drive.

## Uninstallation

1. Ensure `DoInvoice.exe` is closed.
2. Delete the `DoInvoice` folder.

## Changelog

### v2.2 (2026-12-19)
- Updated Excel reference libraries and internal dependencies.

### v2.1 (2023-10-05)
- Improved pre-execution validation checks.

### v2.0 (2023-09-13)
- Updated application name, UI layout, target .NET framework, receipt fields, and Invoice System compliance.

### v1.2 (2018-01-23)
- Added direct printing functionality.

### v1.1 (2015-02-09)
- Added support for blank cells.

### v1.0 (2014-05-02)
- Initial release.

## License

This project is licensed under the MIT License - see the [LICENSE](./LICENSE) file for details.
