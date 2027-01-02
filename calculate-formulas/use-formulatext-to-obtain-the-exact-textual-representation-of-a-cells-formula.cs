using System;
using Aspose.Cells;

namespace FormulaTextDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and access the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // creates an empty workbook
                Worksheet worksheet = workbook.Worksheets[0];          // get the first worksheet

                // -----------------------------------------------------------------
                // 2. Put a formula into a cell.
                //    The formula string must start with an equal sign (=) and use
                //    a comma as the argument separator, as required by Aspose.Cells.
                // -----------------------------------------------------------------
                const string targetCellName = "B2";
                const string formula = "=SUM(A1:A5) + MAX(C1:C3)";

                // Set the formula using the Cells collection.
                // The Formula property stores the exact textual representation.
                worksheet.Cells[targetCellName].Formula = formula;

                // -----------------------------------------------------------------
                // 3. Retrieve the exact textual representation of the formula.
                //    Aspose.Cells provides the Formula property for this purpose.
                //    The property returns the string exactly as it was entered.
                // -----------------------------------------------------------------
                string retrievedFormula = worksheet.Cells[targetCellName].Formula;

                // -----------------------------------------------------------------
                // 4. Output the result.
                // -----------------------------------------------------------------
                Console.WriteLine($"Cell {targetCellName} contains the formula:");
                Console.WriteLine(retrievedFormula);

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook to verify the formula persists.
                // -----------------------------------------------------------------
                const string outputPath = "FormulaTextDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is written to the console.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}