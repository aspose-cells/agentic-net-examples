// Title: Export a worksheet to PDF before and after AutoFitRow in Aspose.Cells for C# and compare the resulting file sizes
// Common Searches: Aspose.Cells C# export worksheet to PDF before and after AutoFitRow and compare file size | how to measure PDF size change caused by AutoFitRow in Aspose.Cells | C# example comparing PDF output of fitted vs non‑fitted rows using Aspose.Cells | determine impact of row auto‑fit on PDF file size with Aspose.Cells C# | save workbook as PDF, auto‑fit rows, and get file size difference in C# Aspose.Cells
// Tags: AutoFitRow PDF export Aspose.Cells C# | PDF size difference with row auto‑fit | Aspose.Cells PdfSaveOptions row height | C# save workbook as PDF before row auto‑fit | evaluate PDF output size after AutoFitRow

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfComparison
{
    // The sample creates a workbook, adds wrapped text, saves it as a PDF, auto‑fits specific rows, saves a second PDF, then reads both files to display and compare their byte sizes, showing how AutoFitRow influences the PDF output size.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define file names
                string nonFittedPdf = "output_nonfitted.pdf";
                string fittedPdf = "output_fitted.pdf";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate cells with data that will cause row height changes
                // Row 0
                worksheet.Cells["A1"].PutValue("This is a very long piece of text that should wrap and increase the row height when auto‑fitted.");
                // Enable text wrapping for the cell
                Style styleA1 = worksheet.Cells["A1"].GetStyle();
                styleA1.IsTextWrapped = true;
                worksheet.Cells["A1"].SetStyle(styleA1);

                // Row 1
                worksheet.Cells["A2"].PutValue("Short text");
                // Row 2
                worksheet.Cells["A3"].PutValue("Another long text that will demonstrate the effect of AutoFitRow on PDF size. It contains multiple sentences to ensure wrapping.");
                Style styleA3 = worksheet.Cells["A3"].GetStyle();
                styleA3.IsTextWrapped = true;
                worksheet.Cells["A3"].SetStyle(styleA3);

                // Save PDF before auto‑fitting rows
                SavePdf(workbook, nonFittedPdf);
                Console.WriteLine($"Saved non‑fitted PDF: {nonFittedPdf}");

                // Auto‑fit the rows that contain data
                // AutoFitRow uses zero‑based row index
                worksheet.AutoFitRow(0);
                worksheet.AutoFitRow(2);

                // Save PDF after auto‑fitting rows
                SavePdf(workbook, fittedPdf);
                Console.WriteLine($"Saved fitted PDF: {fittedPdf}");

                // Compare file sizes
                long sizeNonFitted = new FileInfo(nonFittedPdf).Length;
                long sizeFitted = new FileInfo(fittedPdf).Length;

                Console.WriteLine();
                Console.WriteLine("PDF file size comparison:");
                Console.WriteLine($"Non‑fitted PDF size : {sizeNonFitted} bytes");
                Console.WriteLine($"Fitted PDF size    : {sizeFitted} bytes");

                if (sizeFitted > sizeNonFitted)
                {
                    Console.WriteLine("The fitted PDF is larger, likely due to increased content height.");
                }
                else if (sizeFitted < sizeNonFitted)
                {
                    Console.WriteLine("The fitted PDF is smaller, possibly because excess whitespace was removed.");
                }
                else
                {
                    Console.WriteLine("Both PDFs have the same size.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to save.</param>
        /// <param name="outputPath">The full path of the output PDF file.</param>
        private static void SavePdf(Workbook workbook, string outputPath)
        {
            // Ensure any existing file is deleted to avoid confusion
            if (File.Exists(outputPath))
            {
                File.Delete(outputPath);
            }

            // Use default PDF save options; can be customized if needed
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example customizations (optional)
                // Compliance = PdfCompliance.PdfA1b,
                // OnePagePerSheet = true
            };

            // Save the workbook as PDF
            workbook.Save(outputPath, pdfOptions);
        }
    }
}
