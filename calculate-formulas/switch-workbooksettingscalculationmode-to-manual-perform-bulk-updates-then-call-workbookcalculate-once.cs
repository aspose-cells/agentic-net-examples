using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBulkUpdateDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "BulkUpdateManualCalc.xlsx");

            try
            {
                // 1. Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // 2. Switch calculation mode to Manual
                // This prevents the engine from recalculating after each cell change,
                // which dramatically improves performance for bulk operations.
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // 3. Get the first worksheet and its cells collection
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 4. Perform bulk updates
                // Example: Fill 10,000 rows with sample data and simple formulas.
                const int totalRows = 10000;
                for (int row = 0; row < totalRows; row++)
                {
                    // Column A: a numeric value
                    cells[row, 0].PutValue(row + 1);

                    // Column B: a numeric value (double the value in column A)
                    cells[row, 1].PutValue((row + 1) * 2);

                    // Column C: a formula that sums A and B for the same row
                    // Note: The formula is stored as a string; it will not be evaluated yet.
                    cells[row, 2].Formula = $"=A{row + 1}+B{row + 1}";
                }

                // 5. After all updates are done, trigger a single calculation pass
                workbook.CalculateFormula();

                // 6. Save the workbook to disk
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("All formulas have been calculated in a single pass.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}