// Title: Set custom PDF page margins for each worksheet when converting Excel to PDF with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set worksheet margins before saving as PDF | how to define 1 inch PDF margins in Excel to PDF conversion using Aspose | C# convert Excel file to PDF with custom top and bottom margins Aspose.Cells | adjust PDF page layout margins in Aspose.Cells PDFSaveOptions example | set page margins for all sheets in Aspose.Cells workbook prior to PDF export
// Tags: worksheet page margins Aspose.Cells | excel to pdf conversion custom margins | PdfSaveOptions margin configuration .NET | Aspose.Cells set PageSetup margins | C# export workbook as PDF with margin control

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace CustomPdfMarginsDemo
{
    // The example creates a sample workbook if needed, loads it, applies a 1‑inch top, bottom, left, and right margin to every worksheet via PageSetup, configures PdfSaveOptions, and saves the workbook as a PDF where the custom margins control the content positioning.
    class Program
    {
        static void Main()
        {
            // Paths for the input Excel file and the output PDF file
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                // ------------------------------------------------------------
                // Step 1 – Prepare a source workbook if it does not exist
                // ------------------------------------------------------------
                if (!File.Exists(inputExcelPath))
                {
                    Workbook sampleWb = new Workbook();
                    Worksheet sheet = sampleWb.Worksheets[0];

                    // Populate some data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["A2"].PutValue("Apples");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["A3"].PutValue("Oranges");
                    sheet.Cells["B3"].PutValue(85);
                    sheet.Cells["A4"].PutValue("Total");
                    sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                    // Save the sample workbook
                    sampleWb.Save(inputExcelPath);
                    Console.WriteLine($"Sample workbook created at '{inputExcelPath}'.");
                }

                // ------------------------------------------------------------
                // Step 2 – Load the workbook to be converted
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputExcelPath);

                // ------------------------------------------------------------
                // Step 3 – Set custom page margins (in inches) for each worksheet
                // ------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.PageSetup.TopMargin = 1.0;    // 1 inch top margin
                    ws.PageSetup.BottomMargin = 1.0; // 1 inch bottom margin
                    ws.PageSetup.LeftMargin = 1.0;   // 1 inch left margin
                    ws.PageSetup.RightMargin = 1.0;  // 1 inch right margin
                }

                // ------------------------------------------------------------
                // Step 4 – Configure PDF save options (no margin property needed)
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep the original sheet pagination (optional)
                    OnePagePerSheet = false
                };

                // ------------------------------------------------------------
                // Step 5 – Save the workbook as PDF using the configured options
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved to PDF with custom margins at '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – no hidden failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
