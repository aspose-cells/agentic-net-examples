using System;
using Aspose.Cells;

namespace FreezeFirstRowAndColumnDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Populate some sample data to visualize the freeze effect
                for (int row = 0; row < 20; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        string cellName = CellsHelper.CellIndexToName(row, col);
                        worksheet.Cells[cellName].PutValue($"{cellName}");
                    }
                }

                // Freeze the first row and first column simultaneously.
                // Parameters: row = 1, column = 1, freezedRows = 1, freezedColumns = 1
                // This freezes rows 0 (first row) and columns 0 (first column).
                worksheet.FreezePanes(1, 1, 1, 1);

                // Save the workbook to a file
                string outputPath = "FreezeFirstRowColumn.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The first row and first column are frozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}