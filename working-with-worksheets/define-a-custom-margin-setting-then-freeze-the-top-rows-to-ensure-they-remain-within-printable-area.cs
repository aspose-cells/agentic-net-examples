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
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Report";

            // Populate some sample data
            worksheet.Cells["A1"].PutValue("Header");
            worksheet.Cells["A2"].PutValue("Item 1");
            worksheet.Cells["B2"].PutValue(100);
            worksheet.Cells["A3"].PutValue("Item 2");
            worksheet.Cells["B3"].PutValue(200);

            // -------------------------------------------------
            // Define custom page margins (values are in points;
            // 1 inch = 72 points)
            // -------------------------------------------------
            const double inch = 72.0;
            worksheet.PageSetup.TopMargin = 0.5 * inch;      // 0.5 inch top margin
            worksheet.PageSetup.BottomMargin = 0.5 * inch;   // 0.5 inch bottom margin
            worksheet.PageSetup.LeftMargin = 0.7 * inch;     // 0.7 inch left margin
            worksheet.PageSetup.RightMargin = 0.7 * inch;    // 0.7 inch right margin

            // -------------------------------------------------
            // Freeze the top row so it stays visible and within
            // the printable area when scrolling or printing.
            // Freeze at cell A2 (i.e., freeze 1 row, 0 columns)
            // -------------------------------------------------
            worksheet.FreezePanes("A2", 1, 0);

            // Optionally set the print area to include the header row
            worksheet.PageSetup.PrintArea = "A1:B3";

            // Save the workbook
            string outputPath = "CustomMarginAndFreeze.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors clearly
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}