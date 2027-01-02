using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = Path.Combine(Environment.CurrentDirectory, "input.xlsx");
            string outputPath = Path.Combine(Environment.CurrentDirectory, "output_with_subtotals.xlsx");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);
                Worksheet ws = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Determine parameters for subtotal calculation
                // -----------------------------------------------------------------
                // Assume first row (index 0) contains column headers.
                int columnNameRowIndex = 0;

                // Indexes of the columns to be summed (M and N)
                int columnMIndex = 12; // column M (zero‑based)
                int columnNIndex = 13; // column N (zero‑based)

                // Optional label for the subtotal row
                string functionLabel = "Total";

                // -----------------------------------------------------------------
                // 3. Calculate grand totals for columns M and N
                // -----------------------------------------------------------------
                int firstDataRow = columnNameRowIndex + 1;
                int lastDataRow = ws.Cells.MaxDataRow; // zero‑based index of the last row with data

                double sumM = 0;
                double sumN = 0;

                for (int row = firstDataRow; row <= lastDataRow; row++)
                {
                    // Use DoubleValue to safely retrieve numeric values (non‑numeric cells return 0)
                    sumM += ws.Cells[row, columnMIndex].DoubleValue;
                    sumN += ws.Cells[row, columnNIndex].DoubleValue;
                }

                // -----------------------------------------------------------------
                // 4. Insert a grand total row after the data
                // -----------------------------------------------------------------
                int totalRowIndex = lastDataRow + 1;

                // Place the label in the first column (you can adjust as needed)
                ws.Cells[totalRowIndex, 0].PutValue(functionLabel);

                // Write the calculated sums
                ws.Cells[totalRowIndex, columnMIndex].PutValue(sumM);
                ws.Cells[totalRowIndex, columnNIndex].PutValue(sumN);

                // -----------------------------------------------------------------
                // 5. Save the workbook with the added totals
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Subtotal operation completed successfully. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}