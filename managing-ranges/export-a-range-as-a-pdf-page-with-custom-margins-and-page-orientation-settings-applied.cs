using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // Required for PdfCompliance enum

namespace ExportRangeToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF file path
            string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "RangeExport.pdf");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook and populate data (A1:D20)
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill the range A1:D20 with sample data
                for (int row = 0; row < 20; row++) // rows 0‑19 correspond to A1‑A20
                {
                    for (int col = 0; col < 4; col++) // columns 0‑3 correspond to A‑D
                    {
                        string address = cells[row, col].Name; // e.g., "A1"
                        cells[row, col].PutValue($"{address} value");
                    }
                }

                // ------------------------------------------------------------
                // 2. Define the print area (range to be exported)
                // ------------------------------------------------------------
                string printArea = "A1:D20";
                sheet.PageSetup.PrintArea = printArea;

                // ------------------------------------------------------------
                // 3. Apply custom page settings
                // ------------------------------------------------------------
                // Set page orientation to Landscape
                sheet.PageSetup.Orientation = PageOrientationType.Landscape;

                // Set custom margins (values are in inches)
                sheet.PageSetup.LeftMargin = 0.5;    // 0.5 inch left margin
                sheet.PageSetup.RightMargin = 0.5;   // 0.5 inch right margin
                sheet.PageSetup.TopMargin = 0.75;    // 0.75 inch top margin
                sheet.PageSetup.BottomMargin = 0.75; // 0.75 inch bottom margin

                // ------------------------------------------------------------
                // 4. Configure PDF save options
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Export each worksheet (in this case the defined print area) on a single PDF page
                    OnePagePerSheet = true,

                    // Set PDF/A compliance (optional)
                    Compliance = PdfCompliance.PdfA1b
                };

                // ------------------------------------------------------------
                // 5. Save the defined range as a PDF page
                // ------------------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully created at: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while exporting the range to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}