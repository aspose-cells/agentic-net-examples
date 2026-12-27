using System;
using Aspose.Cells;

namespace AsposeCellsFreezeDemo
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

                // Populate a 5x5 data matrix (A1:E5) with sample values
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        // Example value: (row+1)*(col+1)
                        sheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // Freeze the top‑left 5 × 5 area.
                // Parameters: row, column, freezedRows, freezedColumns
                // Using zero‑based indexes, row = 5 and column = 5 set the split position,
                // and freezedRows = 5, freezedColumns = 5 keep rows 0‑4 and columns 0‑4 fixed.
                sheet.FreezePanes(5, 5, 5, 5);

                // Save the workbook to a file
                string outputPath = "FrozenMatrix.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}