using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfOptimizationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the generated PDF files
            const string standardPdfPath = "StandardSize.pdf";
            const string minimumPdfPath = "MinimumSize.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with some data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate a small table to have content for the PDF
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);
                sheet.Cells["C4"].PutValue(1.2);

                // ------------------------------------------------------------
                // 2. Save using the default (Standard) optimization
                // ------------------------------------------------------------
                PdfSaveOptions standardOptions = new PdfSaveOptions
                {
                    // Explicitly set to Standard for clarity; this is the default value
                    OptimizationType = PdfOptimizationType.Standard
                };

                workbook.Save(standardPdfPath, standardOptions);
                Console.WriteLine($"Saved standard PDF to '{standardPdfPath}'.");

                // ------------------------------------------------------------
                // 3. Save using MinimumSize optimization
                // ------------------------------------------------------------
                PdfSaveOptions minimumOptions = new PdfSaveOptions
                {
                    OptimizationType = PdfOptimizationType.MinimumSize
                };

                workbook.Save(minimumPdfPath, minimumOptions);
                Console.WriteLine($"Saved minimum‑size PDF to '{minimumPdfPath}'.");

                // ------------------------------------------------------------
                // 4. Compare file sizes
                // ------------------------------------------------------------
                FileInfo standardInfo = new FileInfo(standardPdfPath);
                FileInfo minimumInfo = new FileInfo(minimumPdfPath);

                long standardSize = standardInfo.Length;
                long minimumSize = minimumInfo.Length;

                Console.WriteLine();
                Console.WriteLine($"Standard PDF size : {standardSize:N0} bytes");
                Console.WriteLine($"MinimumSize PDF size : {minimumSize:N0} bytes");

                if (minimumSize < standardSize)
                {
                    Console.WriteLine("Result: MinimumSize optimization successfully reduced the PDF file size.");
                }
                else if (minimumSize == standardSize)
                {
                    Console.WriteLine("Result: Both PDFs have the same size; no reduction observed.");
                }
                else
                {
                    Console.WriteLine("Result: MinimumSize PDF is larger than the standard PDF (unexpected).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}