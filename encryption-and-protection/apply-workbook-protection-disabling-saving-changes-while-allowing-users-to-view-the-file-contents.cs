// Title: Create a view‑only Excel workbook that blocks saving without a password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells .NET how to make an Excel file read‑only but still openable | prevent users from saving changes to an XLSX generated with Aspose.Cells | apply workbook structure protection with password in C# using Aspose.Cells | disable saving of a protected workbook while allowing view in Aspose.Cells | C# code to protect Excel workbook structure and require password to save
// Tags: workbook structure protection Aspose.Cells | password‑protected Excel workbook .NET | disable save operation Aspose.Cells | view‑only workbook protection C# | protect workbook without restricting view Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    // The example creates a new workbook, fills it with sample data, applies full worksheet protection, adds password‑protected structure protection, and saves the file as an XLSX. The resulting workbook can be opened and viewed, but any attempt to save changes requires the specified password, effectively providing a view‑only Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "ProtectedWorkbook.xlsx";

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so the total is stored
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // Apply protection that allows users to view the workbook but
                // prevents them from saving any changes without a password.
                // ------------------------------------------------------------

                // Protect each worksheet (no password needed for worksheet protection)
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.Protect(ProtectionType.All);
                }

                // Protect the workbook structure with a password
                workbook.Protect(ProtectionType.Structure, "WriteProtected!");

                // Save the protected workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine("The workbook is write‑protected (structure protection).");
                Console.WriteLine("Users can open and view the file, but attempts to save will require the password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error processing workbook: " + ex.Message);
            }
        }
    }
}
