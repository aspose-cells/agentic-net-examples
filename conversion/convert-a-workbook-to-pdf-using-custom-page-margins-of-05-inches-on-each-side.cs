// Title: How to convert an Excel workbook to PDF with 0.5‑inch page margins in C# using Aspose.Cells
// Common Searches: C# set 0.5 inch margins for each worksheet before saving Excel as PDF with Aspose.Cells | Aspose.Cells PDFSaveOptions custom margins example in .NET | Apply half‑inch page margins to all sheets when converting XLSX to PDF | Convert Excel to PDF with specific page margins using Aspose.Cells library | Set left, right, top, bottom margins in points for PDF conversion in Aspose.Cells C#
// Tags: Aspose.Cells set worksheet page margins | Excel to PDF conversion with custom margins | PdfSaveOptions margin configuration Aspose.Cells | C# apply half‑inch margins to workbook | Aspose.Cells PDF/A‑1b compliance example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithMargins
{
    // The sample loads an Excel workbook, sets a 0.5‑inch (36 pt) margin on all sides of every worksheet, configures PdfSaveOptions (including PDF/A‑1b compliance), and saves the workbook as a PDF file.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the source workbook (e.g., input.xlsx).  
        /// args[1] – path for the generated PDF (e.g., output.pdf).  
        /// If arguments are omitted, defaults "input.xlsx" and "output.pdf" are used.
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input and output file names
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Validate source file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Define margin size: 0.5 inch = 36 points (1 inch = 72 points)
                const double halfInchInPoints = 36.0;

                // Apply margins to every worksheet in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PageSetup ps = sheet.PageSetup;
                    ps.LeftMargin = halfInchInPoints;
                    ps.RightMargin = halfInchInPoints;
                    ps.TopMargin = halfInchInPoints;
                    ps.BottomMargin = halfInchInPoints;
                }

                // Optional: configure PDF save options (e.g., compliance, one page per sheet)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example settings – adjust as needed
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" successfully converted to PDF with 0.5‑inch margins.");
                Console.WriteLine($"PDF saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
