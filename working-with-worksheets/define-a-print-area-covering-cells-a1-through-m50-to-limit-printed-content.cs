using System;
using Aspose.Cells;

namespace PrintAreaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty Excel file)
                Workbook workbook = new Workbook();

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the print area to cover cells A1 through M50
                // This limits the printed content to the specified range.
                worksheet.PageSetup.PrintArea = "A1:M50";

                // Optional: Add some sample data within the print area for demonstration
                for (int row = 0; row < 50; row++)
                {
                    for (int col = 0; col < 13; col++) // Columns A (0) to M (12)
                    {
                        string cellName = CellsHelper.CellIndexToName(row, col);
                        worksheet.Cells[cellName].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Save the workbook to a file
                string outputPath = "PrintAreaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Print area set to A1:M50.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}