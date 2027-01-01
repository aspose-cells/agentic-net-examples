// Title: Convert an Excel workbook to PDF without external linked images using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel to PDF and ignore external linked pictures | How to skip linked images when saving a workbook as PDF with Aspose.Cells .NET | Reduce PDF size by excluding external images during Excel to PDF conversion using Aspose.Cells | C# Aspose.Cells PdfSaveOptions to prevent loading external resources | Use NullStreamProvider to omit linked pictures in Aspose.Cells PDF export
// Tags: exclude linked pictures NullStreamProvider Aspose.Cells | resource loading type skip Aspose.Cells | auto compress pictures workbook Aspose.Cells | PdfSaveOptions PDF/A-1b compliance Aspose.Cells | Excel to PDF conversion reduced file size Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, assigns a custom NullStreamProvider that sets ResourceLoadingType to Skip to ignore external linked images, enables automatic picture compression, configures PdfSaveOptions with OnePagePerSheet disabled and PDF/A‑1b compliance, ensures the output directory exists, and saves the workbook as a PDF with a minimal file size.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // Exclude external linked images by using a stream provider that skips them
            // ------------------------------------------------------------
            workbook.Settings.ResourceProvider = new NullStreamProvider();

            // Optional: compress embedded pictures automatically
            workbook.Settings.AutoCompressPictures = true;

            // ------------------------------------------------------------
            // Prepare PDF save options (customise as required)
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = false,
                Compliance = PdfCompliance.PdfA1b
            };

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Workbook successfully converted to PDF without external linked images.\nOutput file: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors – do not hide failures
            Console.Error.WriteLine("An error occurred during conversion:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    // Stream provider that skips loading external resources
    private class NullStreamProvider : IStreamProvider
    {
        public void InitStream(StreamProviderOptions options)
        {
            // Skip loading external linked images
            options.ResourceLoadingType = ResourceLoadingType.Skip;
            options.Stream = Stream.Null;
        }

        public void CloseStream(StreamProviderOptions options)
        {
            // No resources to clean up
        }
    }
}
