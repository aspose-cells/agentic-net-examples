// Title: How to restrict an Aspose.Cells PDF export to the first 10 pages using PdfSaveOptions.PageCount in C#
// Common Searches: Aspose.Cells C# export Excel to PDF and limit output to 10 pages | Set PdfSaveOptions.PageCount property to 10 when saving workbook as PDF | C# code to generate PDF from workbook with maximum page count using Aspose.Cells | Limit PDF pagination in Aspose.Cells PDF conversion to first ten pages | How to use PdfSaveOptions to truncate PDF after ten pages in .NET
// Tags: Aspose.Cells PdfSaveOptions page count limit | C# limit PDF pages during Excel to PDF conversion | Aspose.Cells export workbook to PDF with page restriction | PdfSaveOptions PageCount usage in .NET | Excel to PDF pagination control Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfPageLimitDemo
{
    // The example loads an existing workbook or creates a sample one with 500 rows, configures the print area and page setup, then creates a PdfSaveOptions object with PageCount set to 10 (and optional settings such as OnePagePerSheet and PDF/A‑1b compliance). Finally, it saves the workbook as a PDF, ensuring the output contains no more than the first ten pages.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (if you have one). If the file does not exist, a sample workbook will be created.
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a sample workbook with enough data to generate multiple PDF pages
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate 500 rows with sample text to force pagination
                    for (int row = 0; row < 500; row++)
                    {
                        cells[row, 0].PutValue($"Row {row + 1}");
                    }

                    // Adjust page setup to make pagination more evident
                    sheet.PageSetup.PrintArea = "A1:A500";
                    sheet.PageSetup.FitToPagesWide = 1;
                    sheet.PageSetup.FitToPagesTall = 0; // Let rows flow onto multiple pages

                    Console.WriteLine("Created a sample workbook with 500 rows.");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Limit the output to the first 10 pages
                    PageCount = 10,

                    // Optional: you can also set OnePagePerSheet, Compliance, etc.
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Define output PDF path
                string outputPath = "LimitedPagesOutput.pdf";

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputPath}\" with a maximum of {pdfOptions.PageCount} pages.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF generation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
