using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitRowsBeforeFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Change this to a valid file on your machine.
            const string inputPath = "input.xlsx";
            // Path where the modified workbook will be saved.
            const string outputPath = "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (you can change the index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Auto‑fit all rows.
                // ------------------------------------------------------------
                // Iterate through used rows and auto‑fit each one.
                int maxRow = worksheet.Cells.MaxDataRow; // zero‑based index of the last row with data
                for (int rowIndex = 0; rowIndex <= maxRow; rowIndex++)
                {
                    worksheet.AutoFitRow(rowIndex);
                }

                Console.WriteLine($"Auto‑fitted rows 0..{maxRow}.");

                // ------------------------------------------------------------
                // 2. Freeze panes.
                // ------------------------------------------------------------
                // Freeze the first three rows and first two columns.
                int freezeRow = 3;    // number of rows to freeze (zero‑based index)
                int freezeColumn = 2; // number of columns to freeze (zero‑based index)

                // FreezePanes(row, column, freezedRows, freezedColumns)
                worksheet.FreezePanes(freezeRow, freezeColumn, freezeRow, freezeColumn);

                Console.WriteLine($"Applied FreezePanes at row {freezeRow}, column {freezeColumn}.");

                // ------------------------------------------------------------
                // 3. Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any runtime errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}