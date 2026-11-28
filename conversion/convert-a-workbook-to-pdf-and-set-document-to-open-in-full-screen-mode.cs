// Title: Convert an Excel workbook to PDF with Aspose.Cells for .NET (full‑screen view not supported)
// Common Searches: how to save an Excel workbook as PDF using Aspose.Cells in C# | Aspose.Cells PDF conversion example with command line arguments | C# code to convert .xlsx to .pdf using Aspose.Cells library | Aspose.Cells PdfSaveOptions usage for workbook to PDF conversion | why Aspose.Cells cannot set PDF to open in full screen mode
// Tags: Aspose.Cells Excel to PDF conversion | PdfSaveOptions configuration Aspose.Cells | C# workbook conversion to PDF Aspose.Cells | full-screen PDF opening limitation Aspose.Cells | command‑line .xlsx to .pdf conversion .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// A C# console program that validates command‑line arguments, loads an Excel workbook with Aspose.Cells, applies PdfSaveOptions (noting the lack of a full‑screen viewer preference), saves the workbook as a PDF, and reports success or any errors.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <inputWorkbookPath> <outputPdfPath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Ensure the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            using (Workbook workbook = new Workbook(inputPath))
            {
                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // NOTE: Aspose.Cells does not provide a direct option to open the PDF in full‑screen mode.
                // The PDF is saved with default viewer preferences.

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
