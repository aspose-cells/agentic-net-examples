// Title: C# batch convert multiple XLSX workbooks to PDF while preserving margins and orientation using Aspose.Cells
// Common Searches: Aspose.Cells C# convert all Excel files in a folder to PDF preserving page margins | How to keep sheet orientation when exporting XLSX to PDF with Aspose.Cells .NET | Batch processing Excel to PDF with PdfSaveOptions OnePagePerSheet false in C# | Convert multiple .xlsx files to PDF while maintaining original pagination using Aspose.Cells | C# script to convert a directory of XLSX files to PDF with layout retention
// Tags: Aspose.Cells batch XLSX to PDF conversion | PdfSaveOptions OnePagePerSheet false example | retain Excel margins and orientation in PDF export | C# folder based Excel to PDF processing | original pagination PDF export with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The C# program reads an input folder (default "InputXlsx"), creates an output folder, enumerates all .xlsx files, loads each workbook with Aspose.Cells, configures PdfSaveOptions with OnePagePerSheet = false to retain the original pagination, margins, and sheet orientation, and saves each workbook as a PDF with the same base name in the output folder, logging successes and any conversion errors.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output folders.
        // If arguments are not provided, use default relative folders.
        string inputFolder = args.Length > 0 ? args[0] : "InputXlsx";
        string outputFolder = args.Length > 1 ? args[1] : "OutputPdf";

        // Validate input folder existence.
        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"Error: Input folder does not exist -> \"{inputFolder}\"");
            return;
        }

        // Ensure the output folder exists.
        Directory.CreateDirectory(outputFolder);

        // Get all .xlsx files in the input folder (non‑recursive).
        string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
        if (xlsxFiles.Length == 0)
        {
            Console.WriteLine($"No .xlsx files found in \"{inputFolder}\".");
            return;
        }

        Console.WriteLine($"Found {xlsxFiles.Length} file(s) to convert.");

        foreach (string xlsxPath in xlsxFiles)
        {
            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(xlsxPath);

                // Create PDF save options that keep the original layout.
                // OnePagePerSheet = false allows the original pagination (page breaks, margins, orientation) to be respected.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    // Optional: set PDF/A compliance if required.
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Build the output PDF path.
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(xlsxPath);
                string pdfPath = Path.Combine(outputFolder, fileNameWithoutExt + ".pdf");

                // Save the workbook as PDF using the options.
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted: \"{xlsxPath}\" → \"{pdfPath}\"");
            }
            catch (Exception ex)
            {
                // Report any failure but continue processing remaining files.
                Console.WriteLine($"Failed to convert \"{xlsxPath}\": {ex.Message}");
            }
        }

        Console.WriteLine("Batch conversion completed.");
    }
}
