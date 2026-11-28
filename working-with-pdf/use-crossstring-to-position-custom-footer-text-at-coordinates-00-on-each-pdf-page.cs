// Title: Add a custom left-aligned footer to each PDF page when saving an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: aspnet add left footer to PDF pages using Aspose.Cells C# | set custom footer text for every page in PDF generated from Excel with Aspose.Cells | Worksheet.PageSetup SetFooter example for PDF output in C# | configure PdfSaveOptions to include footer in Aspose.Cells PDF conversion | how to place footer at bottom left of each PDF page with Aspose.Cells .NET
// Tags: Aspose.Cells custom PDF footer | C# Worksheet.PageSetup SetFooter | PdfSaveOptions PDF/A-1b footer | Excel to PDF conversion with footer Aspose | one page per sheet PDF generation Aspose.Cells | add left section footer Aspose.Cells PDF

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace CustomFooterPdfDemo
{
    // The example creates a workbook, fills it with sample data, uses Worksheet.PageSetup.SetFooter to define a left‑section footer, configures PdfSaveOptions (PDF/A‑1b compliance and one page per sheet), and saves the workbook as a PDF where the custom footer appears at the bottom‑left of every page.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with some data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a few rows of data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["C3"].PutValue(0.3);

                // Auto‑fit columns for better appearance
                sheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 2. Configure PDF save options and add a footer
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };

                // Set footer text (left section) – appears at the bottom‑left of each page
                sheet.PageSetup.SetFooter(0, "© My Company - Confidential");

                // -----------------------------------------------------------------
                // 3. Save the workbook as PDF using the configured options
                // -----------------------------------------------------------------
                string outputPdfPath = "CustomFooterDemo.pdf";
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}'.");
                Console.WriteLine("Custom footer text is positioned at the bottom‑left corner on each page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
