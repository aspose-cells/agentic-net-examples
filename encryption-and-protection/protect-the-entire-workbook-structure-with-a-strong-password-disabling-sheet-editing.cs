// Title: Protect an entire Excel workbook structure and all worksheets with a strong password using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# protect workbook structure with password | How to disable editing on all sheets in an Excel file using Aspose.Cells | Save Excel workbook as password‑protected file with Aspose.Cells .NET | Apply full worksheet protection programmatically with Aspose.Cells C# | Set strong password for workbook and worksheets in Aspose.Cells example
// Tags: workbook structure protection Aspose.Cells | full worksheet protection C# | password‑protected Excel save .NET | disable sheet editing Aspose.Cells | strong password workbook protection C#

using System;
using Aspose.Cells;

// The sample loads an existing XLSX file, applies structure protection to the workbook and full protection to each worksheet using a strong password, then saves the workbook as a password‑protected Excel file with Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Define a strong password for protection
        const string password = "S!tr0ngP@ssw0rd#2026";

        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "protected_output.xlsx";

        try
        {
            // Load the workbook (throws if file does not exist or is invalid)
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // 1. Protect the workbook structure (prevents adding/renaming/deleting sheets)
            // ------------------------------------------------------------
            workbook.Protect(ProtectionType.Structure, password);
            Console.WriteLine("Workbook structure protected.");

            // ------------------------------------------------------------
            // 2. Protect each worksheet to disable editing of cells, formulas, etc.
            // ------------------------------------------------------------
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Protect with all possible protection types
                sheet.Protect(ProtectionType.All, password, null);
                Console.WriteLine($"Worksheet \"{sheet.Name}\" protected.");
            }

            // Save the protected workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}
