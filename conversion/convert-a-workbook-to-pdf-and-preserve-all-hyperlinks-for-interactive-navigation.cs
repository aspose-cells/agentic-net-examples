// Title: Convert an Excel workbook to PDF with active hyperlinks using Aspose.Cells for .NET
// Common Searches: how to keep Excel cell hyperlinks clickable when saving as PDF with Aspose.Cells C# | Aspose.Cells PDFSaveOptions preserve hyperlinks in generated PDF | C# export workbook to PDF while retaining hyperlink navigation | Aspose.Cells convert workbook to PDF with active links across sheets | save Excel to PDF with clickable URLs using Aspose.Cells .NET
// Tags: Aspose.Cells PDFSaveOptions hyperlink retention | Excel workbook to PDF with active hyperlinks | C# export to PDF preserving cell links | PDF/A-1b compliance for hyperlink support | hyperlink preservation in Aspose.Cells PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithHyperlinks
{
    // The example loads or creates an Excel workbook, adds hyperlinks to cells on multiple worksheets, configures PdfSaveOptions (including PDF/A‑1b compliance) to retain clickable links, and saves the workbook as a PDF. The resulting PDF preserves all hyperlinks for interactive navigation, and resources are properly disposed.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            Workbook workbook = null;

            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook (load existing or create a new one)
                // -----------------------------------------------------------------
                if (File.Exists(inputPath))
                {
                    // Load an existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook and add sample data + hyperlinks
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // Sample data
                    sheet.Cells["A1"].PutValue("Aspose.Cells PDF Demo");
                    sheet.Cells["A2"].PutValue("Visit Aspose website:");
                    sheet.Cells["B2"].PutValue("https://www.aspose.com");

                    // Add a hyperlink to cell B2 (row 1, column 1)
                    // Hyperlinks.Add(firstRow, firstColumn, totalRows, totalColumns, hyperlink)
                    sheet.Hyperlinks.Add(1, 1, 1, 1, "https://www.aspose.com");

                    // Add another hyperlink to a different sheet
                    Worksheet sheet2 = workbook.Worksheets.Add("Reference");
                    sheet2.Cells["A1"].PutValue("Open Google");
                    // Cell A1 is row 0, column 0
                    sheet2.Hyperlinks.Add(0, 0, 1, 1, "https://www.google.com");

                    // Save the temporary workbook (optional, just for visual verification)
                    string tempPath = "temp_demo.xlsx";
                    workbook.Save(tempPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created a demo workbook with hyperlinks and saved to \"{tempPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Configure PDF save options to keep hyperlinks active
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Preserve hyperlinks; they will be clickable in the resulting PDF.
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = false
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook as PDF
                // -----------------------------------------------------------------
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF with active hyperlinks: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Dispose workbook if needed
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}
