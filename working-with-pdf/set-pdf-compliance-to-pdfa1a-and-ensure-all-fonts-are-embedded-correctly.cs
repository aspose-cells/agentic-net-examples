using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are not supplied, use default file names in the current directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.pdf";

        // Verify that the input file exists.
        if (!System.IO.File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified Excel file.
            Workbook workbook = new Workbook(inputPath);

            // Create PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Set PDF/A‑1a compliance. This forces full font embedding for PDF/A.
            pdfOptions.Compliance = PdfCompliance.PdfA1a;

            // Ensure that standard Windows TrueType fonts are embedded.
            // For PDF/A‑1a this flag is ignored because fonts are always embedded,
            // but setting it explicitly makes the intent clear.
            pdfOptions.EmbedStandardWindowsFonts = true;

            // (Optional) If the library version supports explicit font embedding mode,
            // force embedding of all fonts. Comment out if the property does not exist.
            // pdfOptions.FontEmbeddingMode = PdfFontEmbeddingMode.EmbedAll;

            // Save the workbook as a PDF with the configured options.
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully saved to \"{outputPath}\" with PDF/A‑1a compliance and full font embedding.");
        }
        catch (Exception ex)
        {
            // Output any exception details to help with troubleshooting.
            Console.Error.WriteLine("An error occurred while converting the workbook to PDF:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}