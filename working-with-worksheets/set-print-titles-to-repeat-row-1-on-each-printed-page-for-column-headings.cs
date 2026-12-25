using System;
using Aspose.Cells;

namespace PrintTitlesExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (you can also load an existing file by using new Workbook("input.xlsx"))
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Populate some sample data with a header row (row 1)
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Category");
                worksheet.Cells["C1"].PutValue("Price");

                for (int i = 2; i <= 30; i++)
                {
                    worksheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                    worksheet.Cells[$"B{i}"].PutValue("General");
                    worksheet.Cells[$"C{i}"].PutValue(10 + i);
                }

                // Set the print title to repeat the first row on every printed page
                // The format is "startRow:endRow". To repeat only row 1, use "1:1".
                worksheet.PageSetup.PrintTitleRows = "1:1";

                // (Optional) If you also want to repeat a column, you could set:
                // worksheet.PageSetup.PrintTitleColumns = "A:A";

                // Save the workbook to a file
                string outputPath = "PrintTitlesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Row 1 will repeat as a print title on each printed page.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}