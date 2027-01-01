using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationOptionsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(0); // Will be used for division by zero

                // Formula that causes a #DIV/0! error
                cells["B1"].Formula = "=A1/A2";

                // Another formula that causes a #N/A error (lookup not found)
                cells["C1"].Formula = "=VLOOKUP(\"Missing\", A1:B2, 2, FALSE)";

                // Before calculation, the cells contain formulas only
                Console.WriteLine("Before calculation:");
                Console.WriteLine($"B1 (Formula): {cells["B1"].Formula}");
                Console.WriteLine($"C1 (Formula): {cells["C1"].Formula}");

                // Perform formula calculation.
                // Aspose.Cells does not expose an IgnoreErrorValue property in the current version,
                // so we calculate normally and then clear error values manually.
                workbook.CalculateFormula();

                // Clear cells that contain error values (simulating IgnoreErrorValue = true)
                ClearIfError(cells["B1"]);
                ClearIfError(cells["C1"]);

                // After calculation, read the results
                Console.WriteLine("\nAfter calculation with simulated IgnoreErrorValue = true:");
                Console.WriteLine($"B1 (Value): {cells["B1"].StringValue}");
                Console.WriteLine($"C1 (Value): {cells["C1"].StringValue}");

                // Save the workbook to verify the results in Excel (optional)
                string outputPath = "CalculationOptionsIgnoreErrorDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Clears the cell value if it contains an error (e.g., #DIV/0!, #N/A).
        /// </summary>
        /// <param name="cell">The cell to check and clear.</param>
        private static void ClearIfError(Cell cell)
        {
            try
            {
                if (cell.IsErrorValue)
                {
                    cell.PutValue(string.Empty);
                }
            }
            catch
            {
                // Swallow any unexpected errors while clearing the cell.
            }
        }
    }
}