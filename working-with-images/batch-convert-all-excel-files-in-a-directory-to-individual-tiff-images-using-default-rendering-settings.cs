// Title: Convert all Excel files in a folder to multi‑page TIFF images with Aspose.Cells for .NET (C#)
// Common Searches: C# batch convert .xls and .xlsx files to TIFF using Aspose.Cells | How to render multiple Excel workbooks to a single multi‑page TIFF in .NET | Aspose.Cells example for converting a directory of Excel files to TIFF images | Programmatically save each Excel workbook as a TIFF file with default settings | Aspose.Cells WorkbookRender convert Excel to TIFF in a loop
// Tags: Aspose.Cells WorkbookRender to TIFF | C# batch Excel to TIFF conversion | ImageOrPrintOptions default TIFF configuration | convert .xls/.xlsx files to multi‑page TIFF | process Excel files in a folder with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExcelToTiffBatch
{
    // The C# program scans a specified input folder for .xls and .xlsx workbooks, loads each with Aspose.Cells, applies default ImageOrPrintOptions for TIFF, uses WorkbookRender to generate a single multi‑page TIFF per workbook, and writes the images to an output directory while logging successes and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If not supplied via command‑line arguments, use default folders relative to the executable.
            string inputDirectory = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputDirectory = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            // Validate input directory.
            if (!Directory.Exists(inputDirectory))
            {
                Console.Error.WriteLine($"Input directory does not exist: {inputDirectory}");
                return;
            }

            // Ensure output directory exists.
            Directory.CreateDirectory(outputDirectory);

            // Get all Excel files (both .xls and .xlsx) in the input folder.
            string[] excelFiles = Directory.GetFiles(inputDirectory, "*.xls*");

            if (excelFiles.Length == 0)
            {
                Console.WriteLine("No Excel files found to process.");
                return;
            }

            foreach (string excelPath in excelFiles)
            {
                try
                {
                    // Load the workbook.
                    Workbook workbook = new Workbook(excelPath);

                    // Set up rendering options for TIFF output.
                    ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Tiff // Default rendering settings; other properties remain at their defaults.
                    };

                    // Create a renderer for the whole workbook.
                    WorkbookRender renderer = new WorkbookRender(workbook, renderOptions);

                    // Build the output file name (same base name, .tiff extension).
                    string outputFileName = Path.GetFileNameWithoutExtension(excelPath) + ".tiff";
                    string outputPath = Path.Combine(outputDirectory, outputFileName);

                    // Render the workbook to a single multi‑page TIFF file.
                    renderer.ToImage(outputPath);

                    Console.WriteLine($"Successfully converted: \"{excelPath}\" → \"{outputPath}\"");
                }
                catch (Exception ex)
                {
                    // Report any failure but continue processing remaining files.
                    Console.Error.WriteLine($"Error converting \"{excelPath}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}
