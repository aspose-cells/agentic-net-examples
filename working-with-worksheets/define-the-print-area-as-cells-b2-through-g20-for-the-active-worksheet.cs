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

            // Get the first (active) worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Optionally set the active cell to the top‑left cell of the print area
            worksheet.ActiveCell = "B2";

            // Define the print area as B2:G20
            worksheet.PageSetup.PrintArea = "B2:G20";

            // Save the workbook to verify the print area
            string outputPath = "PrintAreaDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Print area set to B2:G20. Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}