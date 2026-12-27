using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // Populate some sample data
            for (int i = 0; i < 50; i++)
            {
                sheet.Cells[i, 0].PutValue($"Row {i + 1}");
                sheet.Cells[i, 1].PutValue(i * 10);
            }

            // Set the page orientation to Landscape
            sheet.PageSetup.Orientation = PageOrientationType.Landscape;

            // Enable fit‑to‑width printing (fit to 1 page wide, unlimited pages tall)
            sheet.PageSetup.FitToPagesWide = 1;
            sheet.PageSetup.FitToPagesTall = 0; // 0 means as many pages tall as needed

            // Optionally define the print area
            sheet.PageSetup.PrintArea = "A1:B50";

            // Save the workbook
            string outputPath = "FitToWidthLandscape.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}