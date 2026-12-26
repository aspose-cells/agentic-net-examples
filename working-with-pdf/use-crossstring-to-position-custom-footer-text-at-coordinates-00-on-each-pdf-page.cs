using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfFooterExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a simple table
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["C3"].PutValue(0.3);

                cells["A4"].PutValue("Total");
                cells["C4"].Formula = "=SUM(C2:C3)";

                // -----------------------------------------------------------------
                // 2. Configure page setup for each worksheet to place footer at (0,0)
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    PageSetup ps = ws.PageSetup;

                    // Set all margins to zero so the footer starts at the very edge
                    ps.LeftMargin = 0;
                    ps.RightMargin = 0;
                    ps.TopMargin = 0;
                    ps.BottomMargin = 0;

                    // Ensure the footer is printed (some printers may ignore zero margins)
                    ps.FooterMargin = 0;

                    // Set the custom footer text. Section 0 = left footer.
                    // Using a plain string places the text at the defined margin position.
                    ps.SetFooter(0, "Custom Footer Text – placed at (0,0)");

                    // Optionally, you can also clear the center and right footers
                    ps.SetFooter(1, string.Empty);
                    ps.SetFooter(2, string.Empty);
                }

                // -----------------------------------------------------------------
                // 3. Prepare PDF save options (optional customizations)
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet makes the layout predictable
                    OnePagePerSheet = true,

                    // Ensure the PDF uses the same margins we defined (zero)
                    // No additional compliance settings are required for this demo
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithFooter.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}