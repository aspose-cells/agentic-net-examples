// Title: Password‑protect an entire Excel workbook as read‑only using Aspose.Cells for .NET (C#)
// Common Searches: C# code to set read‑only password protection on every worksheet with Aspose.Cells | Aspose.Cells protect entire workbook as read‑only using a password | How to use ws.Protect with ProtectionType.All in Aspose.Cells .NET | Saving a password‑protected XLSX file with Aspose.Cells C# | Iterate worksheets to apply password protection in Aspose.Cells
// Tags: worksheet password protection Aspose.Cells | read‑only Excel workbook C# Aspose.Cells | ProtectionType.All usage Aspose.Cells | save password‑protected XLSX Aspose.Cells | protect multiple worksheets programmatically C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, iterates through all worksheets, applies full protection with a password using ws.Protect(ProtectionType.All, password, null) to enforce read‑only access, and saves the workbook as a password‑protected XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // OPTIONAL: Set Aspose.Cells license if you have one.
            // ------------------------------------------------------------
            // var license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // ------------------------------------------------------------
            // Load an existing workbook or create a new one with sample data.
            // ------------------------------------------------------------
            string inputPath = "input.xlsx";
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Data";

                // Sample table data
                ws.Cells["A1"].PutValue("ID");
                ws.Cells["B1"].PutValue("Name");
                ws.Cells["A2"].PutValue(1);
                ws.Cells["B2"].PutValue("Alice");
                ws.Cells["A3"].PutValue(2);
                ws.Cells["B3"].PutValue("Bob");

                Console.WriteLine("Created a new workbook with a sample table.");
            }

            // ------------------------------------------------------------
            // Protect every worksheet so that external users have read‑only access.
            // ------------------------------------------------------------
            const string password = "ReadOnly123";

            foreach (Worksheet ws in workbook.Worksheets)
            {
                // Protect the worksheet with the password (read‑only).
                // The third parameter (oldPassword) is not required for new protection, so pass null.
                ws.Protect(ProtectionType.All, password, null);
                Console.WriteLine($"Worksheet \"{ws.Name}\" protected (read‑only).");
            }

            // ------------------------------------------------------------
            // Save the protected workbook.
            // ------------------------------------------------------------
            string outputPath = "protected_output.xlsx";

            // Ensure the directory for the output file exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
