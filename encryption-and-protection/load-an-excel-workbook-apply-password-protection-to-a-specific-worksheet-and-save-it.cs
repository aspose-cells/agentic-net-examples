// Title: Protect a single worksheet with a password using Aspose.Cells for .NET and save the workbook as XLSX
// Common Searches: C# Aspose.Cells protect a worksheet with a password and save as xlsx | How to set ProtectionType.All on a specific sheet using Aspose.Cells .NET | Apply password protection to the first worksheet in an existing Excel file with Aspose.Cells | Save a password‑protected worksheet to a new workbook using Aspose.Cells in C# | Load workbook, protect sheet, and export protected file with Aspose.Cells
// Tags: worksheet password protection Aspose.Cells .NET | protect specific sheet using ProtectionType.All | save protected workbook as xlsx with Aspose.Cells | load existing workbook and apply sheet protection C# | Aspose.Cells worksheet protection API

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetProtection
{
    // The example loads an existing Excel workbook (or creates a new one if missing), selects the first worksheet, applies full protection with a specified password via ProtectionType.All, and saves the result as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // If arguments are provided, they override the defaults.
            string inputPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "ProtectedWorksheet.xlsx";
            string worksheetPassword = "SecurePass123";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();

                    // Add some sample data to the first worksheet for demonstration.
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apples");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("Oranges");
                    ws.Cells["B3"].PutValue(20);
                }

                // Choose the worksheet to protect.
                // Here we protect the first worksheet; you can change the index or name as needed.
                Worksheet targetWorksheet = workbook.Worksheets[0];
                Console.WriteLine($"Applying password protection to worksheet \"{targetWorksheet.Name}\"...");

                // Protect the worksheet with a password.
                // Using ProtectionType.All to protect all aspects of the sheet.
                // The third parameter (oldPassword) is null because the sheet is not yet protected.
                targetWorksheet.Protect(ProtectionType.All, worksheetPassword, null);

                // Save the protected workbook.
                Console.WriteLine($"Saving protected workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
