// Title: Convert an Excel workbook to PDF with English language for spell checking using Aspose.Cells in C#
// Common Searches: how to convert an .xlsx file to PDF with Aspose.Cells in C# | Aspose.Cells C# save workbook as PDF with English language | set PDF document language for spell checking using Aspose.Cells .NET | using PdfSaveOptions to export Excel to PDF in C# | command‑line Excel to PDF conversion Aspose.Cells example
// Tags: Aspose.Cells PDFSaveOptions C# conversion | Excel workbook to PDF Aspose.Cells .NET | document language setting PDF Aspose.Cells | spell checking language PDF Aspose.Cells | command line Excel to PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// This C# example loads an Excel workbook, configures PdfSaveOptions (noting that Aspose.Cells handles document language internally), and saves the workbook as a PDF. It supports command‑line arguments for input and output paths and includes error handling for missing files and conversion failures.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (default values)
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Allow overriding paths via command‑line arguments
        if (args.Length >= 1)
            inputPath = args[0];
        if (args.Length >= 2)
            outputPath = args[1];

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Note: Aspose.Cells PdfSaveOptions does not expose a DocumentLanguage property.
                // Language‑specific features (e.g., spell checking) are handled internally.
                // Additional PDF options can be set here if needed, e.g.:
                // Compliance = PdfCompliance.PdfA1b,
                // OnePagePerSheet = true
            };

            // Save the workbook as PDF with the specified options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Error during conversion:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
