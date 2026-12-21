// Title: Reload an Excel workbook and export to PDF with A5 and A3 paper sizes to compare file sizes using Aspose.Cells for .NET
// Common Searches: C# set printer paper size to A3 when saving Excel as PDF with Aspose.Cells | how to compare PDF file sizes for A5 and A3 paper sizes using Aspose.Cells .NET | reload an existing workbook and export to PDF with multiple paper sizes in C# | measure difference in PDF output size after changing workbook Settings.PaperSize | Aspose.Cells generate PDFs with A5 and A3 paper sizes in the same application
// Tags: Aspose.Cells workbook paper size setting | PDF export with custom paper size using Aspose.Cells | file size comparison of PDFs generated with different paper sizes | reload workbook for repeated PDF conversions | PdfSaveOptions OnePagePerSheet usage

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfPaperSizeComparison
{
    // The sample loads (or creates) an Excel workbook, saves it twice as PDF—first with the printer paper size set to A5, then to A3—records each PDF's byte size, and outputs a comparison indicating which PDF is larger.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input workbook and the generated PDFs
            const string inputWorkbookPath = "sample.xlsx";
            const string pdfA5Path = "output_A5.pdf";
            const string pdfA3Path = "output_A3.pdf";

            try
            {
                // ------------------------------------------------------------
                // Ensure a sample workbook exists (create one if missing)
                // ------------------------------------------------------------
                if (!File.Exists(inputWorkbookPath))
                {
                    CreateSampleWorkbook(inputWorkbookPath);
                    Console.WriteLine($"Created sample workbook at '{inputWorkbookPath}'.");
                }

                // ------------------------------------------------------------
                // First conversion: Paper size A5
                // ------------------------------------------------------------
                Workbook workbookA5 = new Workbook(inputWorkbookPath);
                // Set default printer paper size to A5
                workbookA5.Settings.PaperSize = PaperSizeType.PaperA5;

                // Prepare PDF save options (default options are sufficient)
                PdfSaveOptions pdfOptionsA5 = new PdfSaveOptions
                {
                    // Example: one page per sheet (optional)
                    OnePagePerSheet = false
                };

                // Save as PDF
                workbookA5.Save(pdfA5Path, pdfOptionsA5);
                long sizeA5 = new FileInfo(pdfA5Path).Length;
                Console.WriteLine($"A5 PDF saved to '{pdfA5Path}' – Size: {sizeA5} bytes.");

                // ------------------------------------------------------------
                // Second conversion: Paper size A3 (reload the same workbook)
                // ------------------------------------------------------------
                Workbook workbookA3 = new Workbook(inputWorkbookPath);
                // Change paper size to A3
                workbookA3.Settings.PaperSize = PaperSizeType.PaperA3;

                PdfSaveOptions pdfOptionsA3 = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                workbookA3.Save(pdfA3Path, pdfOptionsA3);
                long sizeA3 = new FileInfo(pdfA3Path).Length;
                Console.WriteLine($"A3 PDF saved to '{pdfA3Path}' – Size: {sizeA3} bytes.");

                // ------------------------------------------------------------
                // Comparison output
                // ------------------------------------------------------------
                Console.WriteLine();
                Console.WriteLine("=== PDF Size Comparison ===");
                Console.WriteLine($"A5 PDF size: {sizeA5} bytes");
                Console.WriteLine($"A3 PDF size: {sizeA3} bytes");

                if (sizeA5 == sizeA3)
                {
                    Console.WriteLine("Both PDFs have the same file size.");
                }
                else
                {
                    long diff = Math.Abs(sizeA3 - sizeA5);
                    string larger = sizeA3 > sizeA5 ? "A3" : "A5";
                    Console.WriteLine($"{larger} PDF is larger by {diff} bytes.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate some data
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(8);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Orange");
            ws.Cells["B4"].PutValue(15);
            ws.Cells["C4"].PutValue(0.4);

            // Add a total formula
            ws.Cells["B5"].Formula = "=SUM(B2:B4)";
            ws.Cells["C5"].Formula = "=SUMPRODUCT(B2:B4,C2:C4)";

            // Auto-fit columns for better appearance
            ws.AutoFitColumns();

            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
