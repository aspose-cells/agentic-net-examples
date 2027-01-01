using System;
using Aspose.Cells;

namespace PrintTitlesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the first (active) worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Optional: add some sample data to visualize the print titles effect
                for (int row = 0; row < 30; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Set print titles for rows 1 to 3 (Excel rows are 1‑based, API expects a string range)
                worksheet.PageSetup.PrintTitleRows = "1:3";

                // Save the workbook to a file
                string outputPath = "PrintTitlesDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Rows 1‑3 are set as print titles and will repeat on each printed page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}