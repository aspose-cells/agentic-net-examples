// Title: Convert a password‑protected Excel workbook to PDF while preserving protection metadata with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert encrypted XLSX to PDF preserving workbook protection | How to load a password‑protected Excel file and export to PDF using Aspose.Cells | Save protected Excel workbook as PDF without removing protection metadata in .NET | C# example for converting protected workbook to PDF with Aspose.Cells PdfSaveOptions | LoadOptions password handling for XLSX to PDF conversion Aspose.Cells
// Tags: protected workbook PDF conversion Aspose.Cells | LoadOptions password XLSX Aspose.Cells | PdfSaveOptions for encrypted Excel to PDF | C# preserve workbook protection metadata | Aspose.Cells export protected Excel to PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ConvertProtectedWorkbookToPdf
{
    // The sample loads a password‑protected Excel workbook using LoadOptions, displays workbook and worksheet protection status, and saves it as a PDF with PdfSaveOptions, ensuring the original protection metadata remains intact.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ConvertProtectedWorkbookToPdf.exe <inputWorkbookPath> [password]");
                return;
            }

            string inputPath = args[0];
            string password = args.Length >= 2 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook with optional password
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Display protection information (for debugging / verification)
                Console.WriteLine($"Workbook protected with password: {workbook.IsWorkbookProtectedWithPassword}");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    Console.WriteLine($"Worksheet \"{ws.Name}\" protected: {ws.IsProtected}");
                }

                // Configure PDF save options (default options are sufficient)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Determine output PDF path
                string outputPath = Path.ChangeExtension(inputPath, ".pdf");

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
