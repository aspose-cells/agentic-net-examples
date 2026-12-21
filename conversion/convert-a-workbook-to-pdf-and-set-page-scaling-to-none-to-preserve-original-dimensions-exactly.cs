// Title: Convert an Excel workbook to PDF without scaling (preserve original size) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to PDF with original page dimensions | How to disable FitToPages scaling when saving a workbook as PDF in .NET | Set worksheet PageSetup Zoom to 100% for PDF conversion with Aspose.Cells | Preserve exact layout during Excel to PDF conversion using Aspose.Cells | C# code to convert .xlsx to PDF without page scaling in Aspose.Cells
// Tags: Aspose.Cells PDFSaveOptions page scaling | Excel to PDF conversion no scaling Aspose.Cells | Worksheet PageSetup Zoom 100 Aspose.Cells | disable FitToPagesWide FitToPagesTall Aspose.Cells | C# workbook.Save PDF without scaling

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfConverter
{
    // The example loads an Excel workbook, sets each worksheet's PageSetup.Zoom to 100 and clears FitToPagesWide/FitToPagesTall to prevent any scaling, then saves the workbook as a PDF using PdfSaveOptions with OnePagePerSheet disabled. It also handles command‑line arguments, default file paths, and ensures the output directory exists.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are provided, use them; otherwise use default file names in the executable directory.
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.xlsx");
                outputPath = Path.Combine(exeDir, "output.pdf");
                Console.WriteLine("Usage: WorkbookToPdfConverter <input.xlsx> <output.pdf>");
                Console.WriteLine("No arguments supplied – using default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file not found – \"{inputPath}\"");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Apply page scaling settings to each worksheet (no scaling).
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Set Zoom to 100% (no scaling).
                    sheet.PageSetup.Zoom = 100;

                    // Disable FitToPages scaling.
                    sheet.PageSetup.FitToPagesWide = 0;
                    sheet.PageSetup.FitToPagesTall = 0;
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Prepare PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on its own pages.
                    OnePagePerSheet = false
                    // ImageCompression option removed – not required for this scenario.
                };

                // Save the workbook as PDF.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{inputPath}\" to PDF with no scaling.");
                Console.WriteLine($"PDF saved at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
