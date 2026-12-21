// Title: Disable shared formulas for an entire workbook by setting MaxRowsOfSharedFormula to 0 with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to turn off shared formulas for all worksheets | set MaxRowsOfSharedFormula to zero to prevent shared formulas in Aspose.Cells | disable multi‑row shared formulas using workbook settings Aspose.Cells .NET | example of using SetSharedFormula when MaxRowsOfSharedFormula is zero | global formula sharing configuration Aspose.Cells C# workbook
// Tags: MaxRowsOfSharedFormula property Aspose.Cells | disable shared formulas workbook C# | global workbook settings formula behavior Aspose.Cells | SetSharedFormula without shared rows Aspose.Cells | Aspose.Cells workbook configuration for formula sharing | prevent shared formula generation Aspose.Cells .NET

using System;
using Aspose.Cells;

namespace MaxRowsSharedFormulaDemo
{
    // The example creates a new Workbook, sets workbook.Settings.MaxRowsOfSharedFormula to 0 to globally disable shared formulas, attempts to apply a shared formula across ten rows (which is blocked), prints the resulting formula in the last cell, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Disable shared formulas for the entire workbook
            workbook.Settings.MaxRowsOfSharedFormula = 0;
            Console.WriteLine("MaxRowsOfSharedFormula set to: " + workbook.Settings.MaxRowsOfSharedFormula);

            // Attempt to set a shared formula that would normally span multiple rows
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            try
            {
                // This call tries to create a shared formula across 10 rows.
                // Because MaxRowsOfSharedFormula is zero, Aspose.Cells will not create a shared formula.
                cells["B1"].SetSharedFormula("=A1", 10, 1);
                Console.WriteLine("SetSharedFormula call succeeded.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Exception while setting shared formula: " + ex.Message);
            }

            // Verify the formula in the last cell of the range
            Console.WriteLine("Formula in B10: " + cells["B10"].Formula);

            // Save the workbook to disk
            string outputPath = "MaxRowsSharedFormulaDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
    }
}
