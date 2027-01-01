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
            worksheet.Name = "SampleData";

            // Populate some sample data (optional, just to illustrate printing)
            for (int row = 0; row < 100; row++)
            {
                // Column A
                worksheet.Cells[row, 0].PutValue($"Item {row + 1}");
                // Column B
                worksheet.Cells[row, 1].PutValue((row + 1) * 10);
                // Column C (additional data)
                worksheet.Cells[row, 2].PutValue($"Description {row + 1}");
            }

            // Set the columns A and B to repeat as titles on each printed page
            // The property expects a range string in A1 style notation
            worksheet.PageSetup.PrintTitleColumns = "A:B";

            // (Optional) Define a print area that covers the data
            worksheet.PageSetup.PrintArea = "A1:C100";

            // Save the workbook
            string outputPath = "PrintTitlesDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. Columns A and B will repeat on each printed page.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}