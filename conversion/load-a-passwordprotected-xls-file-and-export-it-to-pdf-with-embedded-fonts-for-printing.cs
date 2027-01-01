// Title: C# example: Load a password‑protected XLS (Excel 97‑2003) and convert it to PDF with embedded fonts using Aspose.Cells
// Common Searches: C# load encrypted XLS file with Aspose.Cells and save as PDF with embedded fonts | How to open a password‑protected Excel 97‑2003 workbook in .NET and export to PDF | Aspose.Cells PDF conversion preserving fonts for password‑protected XLS documents | Convert protected XLS to PDF in C# using LoadOptions and PdfSaveOptions | Saving an encrypted Excel file to PDF with one page per sheet using Aspose.Cells
// Tags: password protected XLS loading Aspose.Cells | Excel97-2003 to PDF conversion with embedded fonts | PdfSaveOptions OnePagePerSheet C# | LoadOptions password handling for Excel files | Aspose.Cells encrypted workbook export to PDF

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfExport
{
    // A console app that accepts an input XLS path, password, and output PDF path, validates the files, loads the password‑protected Excel 97‑2003 workbook using LoadOptions, configures PdfSaveOptions (fonts are embedded by default and OnePagePerSheet is enabled), and saves the workbook as a PDF suitable for printing.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments: <inputXlsPath> <password> <outputPdfPath>
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsPdfExport <inputXlsPath> <password> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string password = args[1];
            string outputPath = args[2];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            try
            {
                // Load the password‑protected XLS file
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Excel97To2003);
                loadOptions.Password = password;

                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // Configure PDF save options (fonts are embedded by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                    // Additional options such as compliance can be set here if needed
                    // Compliance = PdfCompliance.PdfA1b,
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
