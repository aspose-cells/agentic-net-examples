using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Paths for input Excel file and output PDF file
        const string inputPath = "input.xlsx";
        const string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // -----------------------------------------------------------------
            // 1. Remove printer settings from each worksheet
            // -----------------------------------------------------------------
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // Clear any defined print area
                ws.PageSetup.PrintArea = string.Empty;

                // Attempt to clear printer-specific settings (may be read‑only on some versions)
                try
                {
                    ws.PageSetup.PrinterSettings = null;
                }
                catch
                {
                    // Ignore if the property cannot be set
                }
            }

            // -----------------------------------------------------------------
            // 2. Set paper size to A2 for the whole workbook
            // -----------------------------------------------------------------
            // Set the default paper size for new worksheets
            workbook.Settings.PaperSize = PaperSizeType.PaperA2;

            // Enforce A2 size on each existing worksheet
            foreach (Worksheet ws in workbook.Worksheets)
            {
                ws.PageSetup.PaperSize = PaperSizeType.PaperA2;
            }

            // -----------------------------------------------------------------
            // 3. Save the workbook as PDF
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions();
            // Customize pdfOptions here if needed (e.g., Compliance, OnePagePerSheet, etc.)

            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook has been saved as PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.ToString());
        }
    }
}