// Title: Protect an Excel worksheet with a password and still export its data to CSV using Aspose.Cells for .NET (C#)
// Common Searches: C# protect Excel worksheet with password using Aspose.Cells and export to CSV | Aspose.Cells export data from a protected worksheet to CSV without losing values | How to ignore worksheet protection when saving as CSV with Aspose.Cells for .NET | Save protected workbook as XLSX then generate CSV using Aspose.Cells C# example | Export password‑protected worksheet data to CSV using Aspose.Cells SaveFormat.Csv
// Tags: worksheet password protection Aspose.Cells | CSV export from protected worksheet | Aspose.Cells SaveFormat.Csv handling protection | C# protect worksheet then export CSV | ignore protection during CSV save Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionAndCsvExport
{
    // This example creates a workbook, fills it with sample data, applies password protection to the first worksheet, saves the protected workbook as XLSX, and then exports the same worksheet to CSV using SaveFormat.Csv. The CSV export ignores the protection settings, ensuring all cell values are written to the CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // Fill header
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Score");

                // Fill some rows
                worksheet.Cells["A2"].PutValue("Alice");
                worksheet.Cells["B2"].PutValue(85);
                worksheet.Cells["A3"].PutValue("Bob");
                worksheet.Cells["B3"].PutValue(92);
                worksheet.Cells["A4"].PutValue("Charlie");
                worksheet.Cells["B4"].PutValue(78);

                // -----------------------------------------------------------------
                // 2. Protect the worksheet with a password.
                //    Protection does not affect data retrieval or CSV export.
                // -----------------------------------------------------------------
                string password = "SecretPwd";
                worksheet.Protect(ProtectionType.All, password, null);

                // Save the protected workbook (optional, just to demonstrate protection)
                string protectedXlsxPath = "ProtectedWorkbook.xlsx";
                workbook.Save(protectedXlsxPath, SaveFormat.Xlsx);
                Console.WriteLine($"Protected workbook saved to: {protectedXlsxPath}");

                // -----------------------------------------------------------------
                // 3. Export the worksheet data to CSV.
                //    The protection settings are ignored during CSV export,
                //    so all cell values appear in the CSV file.
                // -----------------------------------------------------------------
                string csvPath = "ExportedData.csv";
                workbook.Save(csvPath, SaveFormat.Csv);
                Console.WriteLine($"Worksheet exported to CSV at: {csvPath}");

                // -----------------------------------------------------------------
                // 4. Verify the CSV content by reading it back and printing to console.
                // -----------------------------------------------------------------
                Console.WriteLine("\n--- CSV Content ---");
                string csvContent = File.ReadAllText(csvPath);
                Console.WriteLine(csvContent);
                Console.WriteLine("--- End of CSV ---");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here.
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
