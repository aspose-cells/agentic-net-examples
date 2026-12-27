using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (if you have one). If not, we will create a sample workbook.
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    // Create a new workbook with some sample data
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apples");
                    ws.Cells["B2"].PutValue(120);
                    ws.Cells["A3"].PutValue("Oranges");
                    ws.Cells["B3"].PutValue(85);
                    ws.Cells["A4"].PutValue("Total");
                    ws.Cells["B4"].Formula = "=SUM(B2:B3)";

                    // Calculate formulas so that the total is evaluated before PDF export
                    workbook.CalculateFormula();

                    Console.WriteLine("Created a sample workbook with data.");
                }

                // Configure page setup for each worksheet: A4 size and landscape orientation
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                    sheet.PageSetup.Orientation = PageOrientationType.Landscape;
                }

                // Prepare PDF save options (optional: you can customize further)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per worksheet (set to false to allow multiple sheets on same page)
                    OnePagePerSheet = false,
                    // Ensure the PDF respects the page setup we defined
                    Compliance = PdfCompliance.PdfA1b
                };

                // Output PDF file path
                string outputPdf = "output.pdf";

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF to '{outputPdf}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}