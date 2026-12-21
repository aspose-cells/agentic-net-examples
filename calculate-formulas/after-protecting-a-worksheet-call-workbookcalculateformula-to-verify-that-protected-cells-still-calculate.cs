// Title: Protect an Excel worksheet and recalculate its formulas with Workbook.CalculateFormula in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# calculate formulas on a protected worksheet | Workbook.CalculateFormula after worksheet protection example | C# protect Excel sheet with password and still evaluate cell formulas using Aspose.Cells | How to recalculate formulas on a locked worksheet in Aspose.Cells for .NET | Verify that protected cells still compute after calling CalculateFormula in Aspose.Cells
// Tags: worksheet password protection Aspose.Cells | formula recalculation on protected sheet | programmatic formula calculation Aspose.Cells | save protected workbook as Xlsx Aspose.Cells | evaluate locked cell formula C#

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionFormulaDemo
{
    // The example creates a workbook, writes numbers to A1 and B1, sets a formula in C1, calculates it, protects the worksheet with a password, recalculates formulas on the protected sheet, reads the result, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the demo workbook will be saved (adjust as needed)
            const string outputPath = "ProtectedFormulaDemo.xlsx";

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                sheet.Cells["A1"].PutValue(10);   // First operand
                sheet.Cells["B1"].PutValue(25);   // Second operand

                // 3. Set a formula that adds the two values (result will be placed in C1)
                sheet.Cells["C1"].Formula = "=A1+B1";

                // 4. Verify the formula result before protection (optional)
                workbook.CalculateFormula(); // Ensure formulas are evaluated
                Console.WriteLine($"Before protection, C1 = {sheet.Cells["C1"].StringValue}");

                // 5. Protect the worksheet with a password
                // ProtectionType.All protects structure, windows, and cells
                const string password = "Secret123!";
                // The overload requires an old password; pass null or empty for a new protection
                sheet.Protect(ProtectionType.All, password, null);
                Console.WriteLine("Worksheet has been protected.");

                // 6. Recalculate all formulas in the workbook (should succeed on protected sheet)
                workbook.CalculateFormula();

                // 7. Retrieve and display the calculated value from the protected cell
                string result = sheet.Cells["C1"].StringValue;
                Console.WriteLine($"After protection and recalculation, C1 = {result}");

                // 8. Save the workbook to verify the protection and formula are persisted
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected errors will be printed to the console
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
