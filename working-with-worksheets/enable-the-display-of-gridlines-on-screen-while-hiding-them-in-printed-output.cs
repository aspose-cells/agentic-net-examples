using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DemoSheet";

            // ------------------------------------------------------------
            // 1. Show gridlines on screen (Excel UI)
            // ------------------------------------------------------------
            worksheet.IsGridlinesVisible = true;

            // ------------------------------------------------------------
            // 2. Hide gridlines in the printed output
            // ------------------------------------------------------------
            // The PageSetup.PrintGridlines property controls whether gridlines are printed.
            worksheet.PageSetup.PrintGridlines = false;

            // Add some sample data so the gridlines are visible when the file is opened
            worksheet.Cells["A1"].PutValue("Column A");
            worksheet.Cells["B1"].PutValue("Column B");
            worksheet.Cells["A2"].PutValue("Item 1");
            worksheet.Cells["B2"].PutValue(123);
            worksheet.Cells["A3"].PutValue("Item 2");
            worksheet.Cells["B3"].PutValue(456);

            // Auto‑fit columns for a cleaner appearance
            worksheet.AutoFitColumns();

            // Save the workbook
            string outputFile = "GridlinesDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
            Console.WriteLine(" - Gridlines are visible when the file is opened in Excel.");
            Console.WriteLine(" - Gridlines will NOT appear on printed pages.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}