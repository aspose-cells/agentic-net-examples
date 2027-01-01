using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    // Entry point
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPdfPath = "output.pdf";

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the source workbook
            Workbook srcWorkbook = new Workbook(inputPath);

            // Prepare PDF save options – you can customize further (e.g., compliance, page size)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example: set compliance to PDF/A for printing
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = false
            };

            // Save the workbook as PDF
            srcWorkbook.Save(outputPdfPath, pdfOptions);

            Console.WriteLine($"PDF saved to \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // NOTE: The original ApplyCustomColorProfile method used System.Drawing types,
    // which are not available without adding the System.Drawing.Common package.
    // Since it is not used in the current workflow, it has been removed to keep the code compile‑ready.
}