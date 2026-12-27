using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for input and output files
        string inputPath = "InputWorkbook.xlsx";
        string outputPath = "OutputWorkbook_WithGridlines.xlsx";
        string pdfPath = "OutputWorkbook_WithGridlines.pdf";

        Workbook workbook = null;

        // Load an existing workbook if it exists; otherwise create a new one
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            workbook = new Workbook();
            Console.WriteLine("Input file not found. Created a new workbook.");
        }

        // Access the first worksheet (or create one if none exists)
        Worksheet worksheet = workbook.Worksheets[0];
        worksheet.Name = "DataSheet";

        // Ensure gridlines are visible on the screen
        worksheet.IsGridlinesVisible = true;

        // Add some sample data to illustrate the gridlines
        worksheet.Cells["A1"].PutValue("Product");
        worksheet.Cells["B1"].PutValue("Quantity");
        worksheet.Cells["A2"].PutValue("Apples");
        worksheet.Cells["B2"].PutValue(120);
        worksheet.Cells["A3"].PutValue("Oranges");
        worksheet.Cells["B3"].PutValue(85);
        worksheet.AutoFitColumns();

        // Enable gridlines when printing the worksheet
        // The correct property is PageSetup.PrintGridlines
        worksheet.PageSetup.PrintGridlines = true;

        // Save the workbook with the new settings
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with gridlines enabled for printing: \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook \"{outputPath}\": {ex.Message}");
            return;
        }

        // Optional: Export to PDF to verify that gridlines appear in the printed output
        try
        {
            workbook.Save(pdfPath, SaveFormat.Pdf);
            Console.WriteLine($"PDF exported (gridlines visible): \"{pdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error exporting PDF \"{pdfPath}\": {ex.Message}");
        }
    }
}