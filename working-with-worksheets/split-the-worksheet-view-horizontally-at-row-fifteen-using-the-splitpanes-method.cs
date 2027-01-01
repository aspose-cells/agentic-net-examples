using System;
using Aspose.Cells;

namespace SplitWorksheetDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "SplitAtRow15.xlsx";

            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Populate sample data
                for (int row = 0; row < 30; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Split the worksheet view horizontally at row 15.
                // Set the active cell to the row after the split line (row 16) and split.
                worksheet.ActiveCell = "A16";
                worksheet.Split();

                Console.WriteLine("Worksheet split horizontally at row 15.");

                // Save the workbook to disk
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}