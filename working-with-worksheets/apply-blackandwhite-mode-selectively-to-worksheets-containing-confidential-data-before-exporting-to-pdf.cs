using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using PdfSaveOptions = Aspose.Cells.PdfSaveOptions; // Alias for the PDF save options class

class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_path> <output_pdf_path>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified Excel file
            Workbook workbook = new Workbook(inputPath);

            // Apply black‑and‑white printing to confidential worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Name.IndexOf("Confidential", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Enable black‑and‑white printing for confidential sheets
                    sheet.PageSetup.BlackAndWhite = true;
                    Console.WriteLine($"Applied black‑and‑white mode to worksheet \"{sheet.Name}\".");
                }
                else
                {
                    // Ensure other sheets retain color printing
                    sheet.PageSetup.BlackAndWhite = false;
                }
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = false // Example setting
                // EmbedStandardFonts property is not available in this version; omitted.
            };

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as PDF using the configured options
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}