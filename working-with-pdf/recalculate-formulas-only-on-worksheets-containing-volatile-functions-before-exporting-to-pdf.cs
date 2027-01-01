using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    // List of common volatile functions in Excel (case‑insensitive)
    private static readonly string[] VolatileFunctions = new[]
    {
        "NOW()", "TODAY()", "RAND()", "RANDBETWEEN(", "OFFSET(", "INDIRECT(", "CELL(", "INFO(", "NOW(", "TODAY("
    };

    static void Main()
    {
        // Paths – adjust as needed
        string inputFile = "input.xlsx";
        string outputFile = "output.pdf";

        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);

            // Iterate through each worksheet and recalculate only if it contains volatile functions
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (WorksheetContainsVolatileFunction(sheet))
                {
                    Console.WriteLine($"Recalculating volatile formulas in worksheet \"{sheet.Name}\"...");
                    // Use default calculation options; recursive = true to handle cross‑sheet dependencies
                    sheet.CalculateFormula(new CalculationOptions(), true);
                }
                else
                {
                    Console.WriteLine($"Skipping worksheet \"{sheet.Name}\" – no volatile functions found.");
                }
            }

            // Save the workbook as PDF
            workbook.Save(outputFile, SaveFormat.Pdf);
            Console.WriteLine($"PDF successfully saved to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Determines whether the specified worksheet contains any volatile functions.
    /// </summary>
    private static bool WorksheetContainsVolatileFunction(Worksheet sheet)
    {
        // Iterate over all cells that have formulas
        foreach (Cell cell in sheet.Cells)
        {
            if (!string.IsNullOrEmpty(cell.Formula))
            {
                string formulaUpper = cell.Formula.ToUpperInvariant();

                foreach (string volatileFunc in VolatileFunctions)
                {
                    if (formulaUpper.Contains(volatileFunc))
                    {
                        return true;
                    }
                }
            }
        }
        return false;
    }
}