using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFreezeRows
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsFreezeRows <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (you can change this to a specific sheet if needed)
                Worksheet sheet = workbook.Worksheets[0];

                // Retrieve the maximum data row index (zero‑based). 
                // MaxDataRow returns -1 if the sheet is completely empty.
                int maxDataRow = sheet.Cells.MaxDataRow;

                if (maxDataRow < 0)
                {
                    Console.WriteLine("The worksheet contains no data. No rows will be frozen.");
                }
                else
                {
                    // Freeze all rows from 0 through maxDataRow.
                    // row and column specify the split cell; freezedRows/Columns specify how many rows/columns to freeze.
                    int freezeRow = maxDataRow + 1; // split occurs after the last data row
                    sheet.FreezePanes(freezeRow, 0, freezeRow, 0);

                    Console.WriteLine($"Maximum data row (zero‑based): {maxDataRow}");
                    Console.WriteLine($"Rows 0 through {maxDataRow} have been frozen.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}