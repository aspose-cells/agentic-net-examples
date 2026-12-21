// Title: How to add an open password with strong encryption to a newly created XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set password to open a new XLSX workbook before saving | Encrypt newly generated Excel file with strong password using Aspose.Cells .NET | C# code to protect a workbook with a password and default encryption in Aspose.Cells | Save an Aspose.Cells workbook as password‑protected XLSX with default strong encryption | Apply open password to workbook.Settings.Password in Aspose.Cells example
// Tags: Aspose.Cells set workbook open password C# | strong encryption default Aspose.Cells XLSX | password protect new Excel workbook .NET | Workbook.Settings.Password usage Aspose.Cells | save password protected XLSX Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, adds data and a formula, recalculates formulas, assigns a strong password via workbook.Settings.Password, and saves the file as a password‑protected XLSX using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add some sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            cells["A1"].PutValue("Sample Data");
            cells["B1"].PutValue(DateTime.Now);
            cells["A2"].PutValue(12345);
            // Set formula for B2
            cells["B2"].Formula = "=SUM(A2)";

            // Recalculate formulas so that the result is stored
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 2. Apply password protection (strong encryption is default)
            // -----------------------------------------------------------------
            // Set the password required to open the workbook
            workbook.Settings.Password = "My$tr0ngP@ssw0rd!";

            // -----------------------------------------------------------------
            // 3. Save the workbook with the protection applied
            // -----------------------------------------------------------------
            string outputPath = "ProtectedWorkbook.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved with password protection at: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
