// Title: How to export an Excel worksheet with solid hair‑line gridlines to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet to PDF with solid gridlines | Set GridlineType to Hair in PdfSaveOptions for PDF rendering | Enable visible gridlines when saving Excel to PDF with Aspose.Cells | C# code sample for rendering solid gridlines in PDF using Aspose.Cells | PdfSaveOptions OnePagePerSheet and hair gridlines example | Verify PDF file contains solid gridlines after export with Aspose.Cells
// Tags: PdfSaveOptions hair gridlines | hair‑line gridlines PDF export Aspose.Cells | C# Excel to PDF with visible gridlines | single page per worksheet PDF Aspose.Cells | render hair‑line gridlines in PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SolidGridlinesPdfDemo
{
    // The example creates a workbook, makes worksheet gridlines visible, fills sample data, and auto‑fits columns. It configures PdfSaveOptions with GridlineType set to Hair and OnePagePerSheet enabled, then saves the workbook as a PDF. After saving, it verifies that the PDF file exists and is non‑empty, prompting the user to open the file and visually confirm that solid hair‑line gridlines are rendered.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated PDF
            string pdfPath = "SolidGridlinesDemo.pdf";

            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // Ensure gridlines are visible in the worksheet
            sheet.IsGridlinesVisible = true;

            // Fill some cells so that gridlines can be observed
            sheet.Cells["A1"].PutValue("Header 1");
            sheet.Cells["B1"].PutValue("Header 2");
            sheet.Cells["C1"].PutValue("Header 3");

            for (int row = 2; row <= 10; row++)
            {
                sheet.Cells[row - 1, 0].PutValue($"R{row - 1}C1");
                sheet.Cells[row - 1, 1].PutValue($"R{row - 1}C2");
                sheet.Cells[row - 1, 2].PutValue($"R{row - 1}C3");
            }

            // Auto‑fit columns for better visual appearance
            sheet.AutoFitColumns();

            // -----------------------------------------------------------------
            // 2. Configure PDF save options to render solid (hair‑line) gridlines
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Render gridlines as solid (hair) lines – the enum provides Dotted and Hair
                GridlineType = GridlineType.Hair,

                // One page per worksheet for easier verification
                OnePagePerSheet = true
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as PDF using the configured options
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while saving PDF: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Simple verification – check that the file exists and has content
            // -----------------------------------------------------------------
            try
            {
                if (File.Exists(pdfPath))
                {
                    FileInfo info = new FileInfo(pdfPath);
                    if (info.Length > 0)
                    {
                        Console.WriteLine($"Verification passed: PDF file size = {info.Length} bytes.");
                        Console.WriteLine("Open the PDF and visually confirm that solid gridlines are displayed.");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: PDF file is empty.");
                    }
                }
                else
                {
                    Console.WriteLine("Verification failed: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Verification error: {ex.Message}");
            }
        }
    }
}
