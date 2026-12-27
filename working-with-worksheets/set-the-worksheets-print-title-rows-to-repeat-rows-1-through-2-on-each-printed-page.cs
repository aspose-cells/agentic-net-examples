using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data (20 rows, 2 columns)
            for (int row = 0; row < 20; row++)
            {
                worksheet.Cells[row, 0].PutValue($"Row {row + 1}");
                worksheet.Cells[row, 1].PutValue((row + 1) * 10);
            }

            // Set the rows that should repeat on every printed page (rows 1 through 2)
            worksheet.PageSetup.PrintTitleRows = "1:2";

            // (Optional) Define a print area that includes the data
            worksheet.PageSetup.PrintArea = "A1:B20";

            // Save the workbook to a file
            string outputPath = "PrintTitleRowsDemo.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}