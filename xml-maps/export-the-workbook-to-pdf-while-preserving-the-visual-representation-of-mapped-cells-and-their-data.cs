using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.LowCode;

class Program
{
    static void Main()
    {
        // Paths for input workbook and output PDF
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Ensure that all formulas are calculated so that the visual data is up‑to‑date
            workbook.CalculateFormula();

            // Configure PDF save options to preserve visual fidelity
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Render each worksheet on a separate page to keep layout intact
                OnePagePerSheet = true
                // Compliance setting is optional; omitted if not available in the current version
            };

            // Set image resampling for high‑quality embedded images
            pdfOptions.SetImageResample(220, 100);

            // Low‑code wrapper (optional but demonstrates the LowCode API)
            LowCodePdfSaveOptions lowCodeOptions = new LowCodePdfSaveOptions
            {
                OutputFile = outputPath,
                PdfOptions = pdfOptions
            };

            // Save the workbook as PDF using the configured options
            workbook.Save(lowCodeOptions.OutputFile, lowCodeOptions.PdfOptions);

            Console.WriteLine($"Workbook successfully exported to PDF: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while exporting the workbook to PDF:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}