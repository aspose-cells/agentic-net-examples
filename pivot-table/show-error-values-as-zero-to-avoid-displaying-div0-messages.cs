// Title: Replace Excel #DIV/0! and other error values with zero using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells replace #DIV/0! error with 0 after formula calculation | How to clear Excel error cells (e.g., #N/A, #VALUE!) using Aspose.Cells in .NET | Aspose.Cells iterate all worksheets and set error values to zero programmatically | Suppress division by zero messages in generated Excel files with Aspose.Cells C# | Replace error values in a workbook before saving with Aspose.Cells API
// Tags: replace error values Aspose.Cells C# | Aspose.Cells zero out #DIV/0! cells | calculate formulas then clear errors Aspose.Cells | iterate worksheets replace errors Aspose.Cells | Excel error handling Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsErrorHandlingDemo
{
    // The example loads or creates an Excel workbook, calculates all formulas, then walks through every worksheet and replaces any cell whose type is an error (such as #DIV/0!, #N/A, #VALUE!) with the numeric value zero before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if you have an existing file, set the path here)
            string inputPath = "input.xlsx";

            // Path to the output workbook
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a sample workbook with a division‑by‑zero formula to illustrate the technique
                    workbook = CreateSampleWorkbook();
                    Console.WriteLine("Created a sample workbook with a division‑by‑zero formula.");
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();
                Console.WriteLine("Formulas calculated.");

                // Replace any error values with zero across all worksheets
                ReplaceErrorValuesInWorkbook(workbook);
                Console.WriteLine("Error values replaced with zero.");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a division‑by‑zero scenario.
        /// </summary>
        /// <returns>A new Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate sample data
            cells["A1"].PutValue(10);   // Numerator
            cells["B1"].PutValue(0);    // Denominator (zero)

            // Formula that will generate #DIV/0!
            cells["C1"].Formula = "=A1/B1";

            // Another cell with a valid formula for comparison
            cells["A2"].PutValue(20);
            cells["B2"].PutValue(5);
            cells["C2"].Formula = "=A2/B2";

            // Calculate formulas immediately so that error values are present before we replace them
            wb.CalculateFormula();

            return wb;
        }

        /// <summary>
        /// Iterates through all worksheets and replaces cells that contain errors with zero.
        /// </summary>
        /// <param name="workbook">The workbook to process.</param>
        private static void ReplaceErrorValuesInWorkbook(Workbook workbook)
        {
            foreach (Worksheet ws in workbook.Worksheets)
            {
                ReplaceErrorValuesInWorksheet(ws);
            }
        }

        /// <summary>
        /// Replaces error cells in a single worksheet with zero.
        /// </summary>
        /// <param name="worksheet">The worksheet to process.</param>
        private static void ReplaceErrorValuesInWorksheet(Worksheet worksheet)
        {
            // Get the maximum used row and column to limit the iteration range
            int maxRow = worksheet.Cells.MaxDataRow;
            int maxCol = worksheet.Cells.MaxDataColumn;

            // If the sheet is completely empty, nothing to do
            if (maxRow < 0 || maxCol < 0)
                return;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = worksheet.Cells[row, col];

                    // Check if the cell contains an error value (e.g., #DIV/0!, #N/A, etc.)
                    if (cell.Type == CellValueType.IsError)
                    {
                        // Replace the error with numeric zero
                        cell.PutValue(0);
                    }
                }
            }
        }
    }
}
