using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Load an existing workbook or create a new one.
            // -----------------------------------------------------------------
            // If you have an input file, replace the below line with:
            // Workbook workbook = new Workbook("input.xlsx");
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Populate some sample data (optional, just to have content).
            // -----------------------------------------------------------------
            sheet.Name = "DemoSheet";
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(15);

            // -----------------------------------------------------------------
            // 3. Apply custom margins of 0.5 inches on all sides.
            // -----------------------------------------------------------------
            // PageSetup properties are expressed in inches.
            sheet.PageSetup.LeftMargin = 0.5;
            sheet.PageSetup.RightMargin = 0.5;
            sheet.PageSetup.TopMargin = 0.5;
            sheet.PageSetup.BottomMargin = 0.5;

            // -----------------------------------------------------------------
            // 4. Scale the worksheet to fit on a single page.
            // -----------------------------------------------------------------
            // Setting both FitToPagesWide and FitToPagesTall to 1 forces the
            // entire sheet to be printed on one page, regardless of its size.
            sheet.PageSetup.FitToPagesWide = 1;
            sheet.PageSetup.FitToPagesTall = 1;

            // Optional: ensure the scaling mode uses the FitToPages settings.
            // When FitToPagesWide/Tall are set, the Zoom property is ignored.
            // However, setting it to 100% makes the intent clear.
            sheet.PageSetup.Zoom = 100;

            // -----------------------------------------------------------------
            // 5. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}