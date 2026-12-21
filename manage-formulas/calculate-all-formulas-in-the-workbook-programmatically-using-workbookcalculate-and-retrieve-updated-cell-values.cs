// Title: Calculate all formulas in an Excel workbook and retrieve the evaluated cell values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# calculate all workbook formulas and get updated cell values | How to programmatically evaluate formulas in an Excel file with Aspose.Cells .NET | Retrieve calculated results from cells after Workbook.CalculateFormula in C# | Save Excel workbook with evaluated formulas using Aspose.Cells for .NET | Iterate through used cells to display formula results with Aspose.Cells
// Tags: Workbook.CalculateFormula method usage | reading cell string values after calculation | saving workbook with evaluated formulas | enumerating used cells in Aspose.Cells | generating sample workbook with formulas

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaCalculation
{
    // The example loads an existing Excel file or creates a sample workbook containing numeric data and formulas, calls Workbook.CalculateFormula() to evaluate every formula across all worksheets, iterates through all used cells to output each cell's address and its calculated string value, and finally saves the workbook with the evaluated results to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change as needed.
            string inputPath = "InputWorkbook.xlsx";
            string outputPath = "CalculatedWorkbook.xlsx";

            Workbook workbook = null;

            // Load existing workbook or create a sample one if the file does not exist.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook with formulas.");
                workbook = CreateSampleWorkbook();
                try
                {
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // ------------------------------------------------------------
            // Calculate all formulas in the workbook.
            // ------------------------------------------------------------
            try
            {
                // The Workbook class provides a CalculateFormula method that evaluates
                // every formula in every worksheet. This is equivalent to Excel's
                // automatic calculation.
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been calculated successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during formula calculation: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // Retrieve and display updated cell values.
            // ------------------------------------------------------------
            Console.WriteLine("\n--- Updated Cell Values ---");
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Console.WriteLine($"\nWorksheet: {sheet.Name}");
                Cells cells = sheet.Cells;

                // Iterate through all used cells.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell != null && cell.Type != CellValueType.IsNull)
                        {
                            // Use the cell's string representation for display.
                            string address = cell.Name; // e.g., "A1"
                            string value = cell.StringValue;
                            Console.WriteLine($"{address}: {value}");
                        }
                    }
                }
            }

            // ------------------------------------------------------------
            // Save the workbook with calculated values.
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nCalculated workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save calculated workbook: {ex.Message}");
            }
        }

        /// <returns>A Workbook instance with sample content.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate some numeric data.
            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(20);
            ws.Cells["A3"].PutValue(30);

            // Add formulas that depend on the data above.
            ws.Cells["B1"].Formula = "=SUM(A1:A3)";          // Expected 60
            ws.Cells["B2"].Formula = "=AVERAGE(A1:A3)";     // Expected 20
            ws.Cells["B3"].Formula = "=MAX(A1:A3)";         // Expected 30
            ws.Cells["B4"].Formula = "=MIN(A1:A3)";         // Expected 10
            ws.Cells["B5"].Formula = "=A1*A2+A3";          // Expected 10*20+30 = 230

            // Add a formula that references another sheet (will be calculated after the sheet exists).
            Worksheet ws2 = wb.Worksheets.Add("ReferenceSheet");
            ws2.Cells["A1"].PutValue(5);
            ws2.Cells["A2"].PutValue(15);
            ws.Cells["C1"].Formula = "=ReferenceSheet!A1+ReferenceSheet!A2"; // Expected 20

            return wb;
        }
    }
}
