// Title: Load a workbook, change the SUM range in cell C2, recalculate formulas, and verify the new result with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook and edit cell formula range | How to recalculate Excel formulas after changing a SUM range using Aspose.Cells | Programmatically update SUM(B2:B3) to SUM(B2:B4) in an .xlsx with Aspose.Cells | Verify updated formula value after modifying cell reference in Aspose.Cells .NET | Reload saved Excel file and recalculate all formulas with Aspose.Cells
// Tags: load workbook Aspose.Cells .xlsx | modify cell formula Aspose.Cells | recalculate formulas Aspose.Cells | update SUM range C# Aspose.Cells | verify calculated cell value Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a temporary workbook, writes numbers to B2‑B4, sets C2 to =SUM(B2:B3), calculates and displays the result, saves the file, reloads it, confirms the saved formula and value, changes C2 to =SUM(B2:B4), recalculates all formulas, and prints the updated result before cleaning up.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook, add data and a formula, then save it.
            // -----------------------------------------------------------------
            string tempFile = Path.Combine(Path.GetTempPath(), "FormulaDemo.xlsx");

            // Create a new workbook and get the first worksheet.
            Workbook wbCreate = new Workbook();
            Worksheet wsCreate = wbCreate.Worksheets[0];

            // Populate some cells with numeric data.
            wsCreate.Cells["B2"].PutValue(10);
            wsCreate.Cells["B3"].PutValue(20);
            wsCreate.Cells["B4"].PutValue(30);

            // Original formula: sum of B2:B3 (result should be 30).
            wsCreate.Cells["C2"].Formula = "=SUM(B2:B3)";

            // Calculate formulas and display the original result.
            wbCreate.CalculateFormula();
            Console.WriteLine("Original formula in C2: " + wsCreate.Cells["C2"].Formula);
            Console.WriteLine("Original calculated value in C2: " + wsCreate.Cells["C2"].StringValue);

            // Save the workbook to a temporary file.
            wbCreate.Save(tempFile, SaveFormat.Xlsx);
            wbCreate.Dispose();

            // -----------------------------------------------------------------
            // 2. Load the workbook from the file, modify the formula, recalculate.
            // -----------------------------------------------------------------
            Workbook wbLoad = new Workbook(tempFile);
            Worksheet wsLoad = wbLoad.Worksheets[0];

            // Verify that the loaded formula and value match what we saved.
            Console.WriteLine("\nAfter loading:");
            Console.WriteLine("Loaded formula in C2: " + wsLoad.Cells["C2"].Formula);
            Console.WriteLine("Loaded calculated value in C2: " + wsLoad.Cells["C2"].StringValue);

            // Change the formula to reference a different range (B2:B4).
            wsLoad.Cells["C2"].Formula = "=SUM(B2:B4)";

            // Recalculate all formulas in the workbook.
            wbLoad.CalculateFormula();

            // Output the updated formula and its new calculated value.
            Console.WriteLine("\nAfter modifying formula:");
            Console.WriteLine("Modified formula in C2: " + wsLoad.Cells["C2"].Formula);
            Console.WriteLine("New calculated value in C2: " + wsLoad.Cells["C2"].StringValue);

            // Clean up: delete the temporary file.
            if (File.Exists(tempFile))
            {
                File.Delete(tempFile);
            }

            wbLoad.Dispose();
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
