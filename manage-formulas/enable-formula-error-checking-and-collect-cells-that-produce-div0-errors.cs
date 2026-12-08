// Title: Find and list cells that produce #DIV/0! errors after recalculating formulas with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# locate cells with #DIV/0! after CalculateFormula | C# retrieve addresses of division by zero errors in an Excel workbook using Aspose.Cells | Iterate worksheet cells and filter error values with Aspose.Cells .NET API | Detect and collect #DIV/0! error cells programmatically in Excel using Aspose.Cells | Calculate all formulas then get error cell references with Aspose.Cells for .NET
// Tags: Aspose.Cells calculate formulas | Aspose.Cells detect division by zero errors | Aspose.Cells enumerate worksheet cells | Aspose.Cells filter cells by error type | Aspose.Cells save workbook after error analysis

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaErrorCheckDemo
{
    // The example loads or creates an Excel workbook, recalculates all formulas, iterates through each cell in the first worksheet, checks for the CellValueType.IsError flag and the "#DIV/0!" string, gathers the addresses of those cells, prints the list, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook.
                string inputPath = "input.xlsx";

                // Load the workbook; if it does not exist, create a sample workbook.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Recalculate all formulas so that error values are generated.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // Collect cells that contain the #DIV/0! error.
                // ------------------------------------------------------------
                List<string> div0Cells = new List<string>();
                foreach (Cell cell in sheet.Cells)
                {
                    // Check for error type and compare the error string.
                    if (cell.Type == CellValueType.IsError && cell.StringValue == "#DIV/0!")
                    {
                        div0Cells.Add(cell.Name); // Cell.Name returns the address like "A1".
                    }
                }

                // ------------------------------------------------------------
                // Output the results.
                // ------------------------------------------------------------
                Console.WriteLine();
                Console.WriteLine("Cells that produced #DIV/0! errors:");
                if (div0Cells.Count == 0)
                {
                    Console.WriteLine("  None found.");
                }
                else
                {
                    foreach (string address in div0Cells)
                    {
                        Console.WriteLine($"  {address}");
                    }
                }

                // Save the workbook (optional).
                string outputPath = "output_with_error_check.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine();
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <returns>A Workbook instance with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Normal data.
            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(0);
            ws.Cells["B1"].PutValue(5);
            ws.Cells["B2"].PutValue(2);

            // Formulas that will cause division by zero.
            ws.Cells["C1"].Formula = "=A1/A2"; // 10 / 0 -> #DIV/0!
            ws.Cells["C2"].Formula = "=B1/0";  // 5 / 0  -> #DIV/0!
            ws.Cells["C3"].Formula = "=B2/A2"; // 2 / 0  -> #DIV/0!

            // A formula that does NOT cause an error for comparison.
            ws.Cells["C4"].Formula = "=B2/A1"; // 2 / 10 -> 0.2

            // Calculate once so that the workbook initially contains the error values.
            wb.CalculateFormula();

            return wb;
        }
    }
}
