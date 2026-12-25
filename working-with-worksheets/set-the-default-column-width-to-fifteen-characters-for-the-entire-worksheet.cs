using System;
using Aspose.Cells;

namespace SetDefaultColumnWidthDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet in the workbook
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the default column width for the entire worksheet to 15 characters
                // The property is on the Cells collection of the worksheet.
                worksheet.Cells.StandardWidth = 15;

                // Optional: add a few cells to demonstrate the width effect
                worksheet.Cells["A1"].PutValue("Short");
                worksheet.Cells["B1"].PutValue("This is a longer text that will wrap or be truncated based on column width");
                worksheet.Cells["C1"].PutValue(12345);

                // Save the workbook to a file
                string outputPath = "DefaultColumnWidth.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Default column width set to 15 characters.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}