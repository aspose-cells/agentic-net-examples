using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (you can also load an existing file by using new Workbook("input.xlsx"))
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleSheet";

            // Populate some sample data (20 rows, 5 columns)
            for (int row = 0; row < 20; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Configure rows 1 to 3 to repeat on every printed page
            // The property expects an Excel‑style range string, e.g., "1:3"
            sheet.PageSetup.PrintTitleRows = "1:3";

            // (Optional) Define a print area that covers the data
            sheet.PageSetup.PrintArea = "$A$1:$E$20";

            // Save the workbook
            string outputPath = "RowsRepeatPrintTitle.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\". Rows 1‑3 will repeat on each printed page.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}