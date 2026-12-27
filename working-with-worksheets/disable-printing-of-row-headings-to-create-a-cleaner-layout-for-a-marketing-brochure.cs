using System;
using Aspose.Cells;

namespace MarketingBrochureLayout
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet (default sheet)
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Brochure";

                // Populate some sample marketing data
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Description");
                cells["C1"].PutValue("Price");
                cells["A2"].PutValue("SuperWidget");
                cells["B2"].PutValue("High‑performance widget for all needs");
                cells["C2"].PutValue(49.99);
                cells["A3"].PutValue("MegaGadget");
                cells["B3"].PutValue("Advanced gadget with AI features");
                cells["C3"].PutValue(129.99);
                cells["A4"].PutValue("UltraTool");
                cells["B4"].PutValue("All‑in‑one tool for professionals");
                cells["C4"].PutValue(79.50);

                // Adjust column widths for better appearance
                sheet.AutoFitColumns();

                // ----- Core requirement: Disable printing of row (and column) headings -----
                // Row headings are the numeric labels on the left side of the sheet.
                // Setting PrintHeadings to false ensures they are not printed.
                sheet.PageSetup.PrintHeadings = false;

                // Optional: Define a print area that covers the used range
                sheet.PageSetup.PrintArea = "A1:C4";

                // Optional: Set orientation and scaling for brochure layout
                sheet.PageSetup.Orientation = PageOrientationType.Portrait;
                sheet.PageSetup.FitToPagesWide = 1;
                sheet.PageSetup.FitToPagesTall = 0; // Let height adjust automatically

                // Save the workbook to a file
                string outputPath = "MarketingBrochure.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Row headings will not be printed when this file is printed.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors; do not hide failures
                Console.Error.WriteLine("An error occurred while creating the brochure workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}