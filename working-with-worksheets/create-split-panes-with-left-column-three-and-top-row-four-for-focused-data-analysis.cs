using System;
using Aspose.Cells;

namespace SplitPanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Populate sample data for visual verification
                for (int row = 0; row < 20; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Freeze panes: left 3 columns and top 4 rows
                // row = 4, column = 3 specify the split position (zero‑based)
                // freezedRows = 4, freezedColumns = 3 define the frozen area size
                worksheet.FreezePanes(4, 3, 4, 3);

                // Save the workbook
                string outputPath = "SplitPanesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Freeze panes created with left column = 3 and top row = 4.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating split panes:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}