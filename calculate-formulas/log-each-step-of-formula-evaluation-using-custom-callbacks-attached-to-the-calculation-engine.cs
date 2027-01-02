using System;
using System.IO;
using Aspose.Cells;

/// <summary>
/// Demonstrates how to log each step of formula evaluation by iterating over cells
/// containing formulas and then performing the calculation using Aspose.Cells.
/// </summary>
class Program
{
    /// <summary>
    /// Logs information about a cell that contains a formula.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet.</param>
    /// <param name="address">A1 style address of the cell.</param>
    /// <param name="formula">The formula string.</param>
    private static void LogFormula(string sheetName, string address, string formula)
    {
        Console.WriteLine("=== Formula Evaluation Step ===");
        Console.WriteLine($"Sheet   : {sheetName}");
        Console.WriteLine($"Cell    : {address}");
        Console.WriteLine($"Formula : {formula}");
        Console.WriteLine();
    }

    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data / formulas.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Simple numeric data
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(5);

            // Formulas that will trigger multiple function evaluations
            cells["B1"].Formula = "=SUM(A1:A2)";                     // SUM
            cells["B2"].Formula = "=AVERAGE(A1:A3)";                // AVERAGE
            cells["B3"].Formula = "=IF(A3>10,\"High\",\"Low\")";    // IF
            cells["B4"].Formula = "=MAX(A1,A2,A3)";                 // MAX
            cells["B5"].Formula = "=MIN(A1,A2,A3)";                 // MIN

            // -----------------------------------------------------------------
            // 2. Log each formula before calculation.
            // -----------------------------------------------------------------
            Console.WriteLine("Logging formulas before calculation...\n");
            for (int row = 0; row <= 4; row++)
            {
                string address = CellsHelper.CellIndexToName(row, 1); // column B (index 1)
                Cell cell = cells[address];
                if (!string.IsNullOrEmpty(cell.Formula))
                {
                    LogFormula(sheet.Name, address, cell.Formula);
                }
            }

            // -----------------------------------------------------------------
            // 3. Perform calculation using the built‑in engine.
            // -----------------------------------------------------------------
            Console.WriteLine("Starting formula calculation...\n");
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 4. Display the resulting values to verify the computation.
            // -----------------------------------------------------------------
            Console.WriteLine("=== Calculation Results ===");
            for (int row = 0; row <= 4; row++)
            {
                string address = CellsHelper.CellIndexToName(row, 1); // column B (index 1)
                Console.WriteLine($"{address}: {cells[address].Value}");
            }

            // -----------------------------------------------------------------
            // 5. Save the workbook (optional – demonstrates that the file is
            //    still usable after calculation).
            // -----------------------------------------------------------------
            string outPath = "LoggedFormulaEvaluation.xlsx";
            try
            {
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outPath}'.");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine("\nFailed to save the workbook:");
                Console.WriteLine(saveEx.ToString());
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.ToString());
        }
    }
}