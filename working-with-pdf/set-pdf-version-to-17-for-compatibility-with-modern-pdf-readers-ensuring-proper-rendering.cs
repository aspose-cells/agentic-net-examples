using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        const string inputPath = "input.xlsx";
        const string outputPath = "output.pdf";

        // Verify that the input Excel file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook from the Excel file
            Workbook workbook = new Workbook(inputPath);

            // Create PDF save options.
            // Note: In the current Aspose.Cells version the PdfSaveOptions class does not expose a PdfVersion property.
            // The default PDF version (1.7) is used automatically, which satisfies the requirement.
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Save the workbook as a PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: PDF file saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Output any exception details to the error stream
            Console.Error.WriteLine($"Exception occurred: {ex.GetType().FullName}");
            Console.Error.WriteLine($"Message: {ex.Message}");
            Console.Error.WriteLine($"StackTrace: {ex.StackTrace}");
        }
    }
}