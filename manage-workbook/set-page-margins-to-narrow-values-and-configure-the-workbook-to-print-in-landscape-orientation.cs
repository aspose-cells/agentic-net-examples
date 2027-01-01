// Title: Set narrow page margins and print in landscape orientation using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set page margins to 0.5 cm for Excel workbook | C# Aspose.Cells change worksheet orientation to landscape before saving | Apply same narrow margins to all worksheets using Aspose.Cells .NET | Set print layout margins in points with Aspose.Cells PageSetup | Configure workbook-wide page setup for landscape printing in Aspose.Cells
// Tags: set narrow margins Aspose.Cells PageSetup | landscape orientation Aspose.Cells workbook | apply page setup to all worksheets C# | print layout configuration Excel Aspose.Cells | margin values in points Aspose.Cells

using System;
using Aspose.Cells;

namespace SetPageMarginsAndLandscape
{
    // The example creates a workbook, adds sample data, calculates formulas, then uses the PageSetup object to assign 0.5 cm (≈14.17 points) margins on all sides and switches the print orientation to Landscape for each worksheet before saving the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Add some sample data so the printed area is not empty
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so the total value is evaluated
                workbook.CalculateFormula();

                // Configure page setup for the worksheet
                PageSetup pageSetup = sheet.PageSetup;

                // Set narrow margins (values are in points; 1 cm = 28.3465 points)
                // Here we use 0.5 cm ≈ 14.17 points for each margin
                double narrowMarginPoints = 14.17;
                pageSetup.LeftMargin = narrowMarginPoints;
                pageSetup.RightMargin = narrowMarginPoints;
                pageSetup.TopMargin = narrowMarginPoints;
                pageSetup.BottomMargin = narrowMarginPoints;

                // Set orientation to Landscape
                pageSetup.Orientation = PageOrientationType.Landscape;

                // Optionally, set the same settings for all worksheets in the workbook
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.PageSetup.LeftMargin = narrowMarginPoints;
                    ws.PageSetup.RightMargin = narrowMarginPoints;
                    ws.PageSetup.TopMargin = narrowMarginPoints;
                    ws.PageSetup.BottomMargin = narrowMarginPoints;
                    ws.PageSetup.Orientation = PageOrientationType.Landscape;
                }

                // Alternatively, set workbook‑wide orientation (affects all sheets)
                // workbook.Settings.SetPageOrientationType(PageOrientationType.Landscape);

                // Save the workbook
                string outputPath = "NarrowMarginsLandscape.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Page margins set to narrow values and orientation set to Landscape.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
