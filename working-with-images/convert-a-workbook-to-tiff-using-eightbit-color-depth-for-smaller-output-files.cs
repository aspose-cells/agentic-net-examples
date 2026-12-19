// Title: Convert Excel workbook to 8‑bit multi‑page TIFF with LZW compression using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to 8‑bit TIFF with LZW compression | Generate multi‑page TIFF from Excel using Aspose.Cells and set color depth to 256 colors | C# code to convert .xlsx to 8‑bit TIFF image using ImageOrPrintOptions | How to set TIFF color depth to 8‑bit in Aspose.Cells rendering options | Save Excel sheets as a single TIFF file with 150 DPI using Aspose.Cells .NET | Command line tool for converting Excel to 8‑bit TIFF with Aspose.Cells
// Tags: Aspose.Cells TIFF conversion with 8‑bit color depth | ImageOrPrintOptions set TiffColorDepth Format8bpp | WorkbookRender export multi‑page TIFF | LZW compression for TIFF output in Aspose.Cells | C# Excel to TIFF conversion Aspose.Cells | Set DPI for TIFF rendering Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WorkbookToTiff
{
    // The sample loads an Excel workbook, configures ImageOrPrintOptions for TIFF output (LZW compression, 8‑bit color depth, 150 DPI), and uses WorkbookRender to produce a single multi‑page TIFF file. It supports command‑line arguments, default file handling, and explicit resource cleanup.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.xlsx");
                outputPath = Path.Combine(exeDir, "output_8bit.tiff");

                Console.WriteLine("Usage: WorkbookToTiff <input.xlsx> <output.tiff>");
                Console.WriteLine("No arguments supplied. Falling back to default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure image rendering options for TIFF
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                                   // Target format
                    TiffCompression = TiffCompression.CompressionLZW,            // LZW compression
                    TiffColorDepth = ColorDepth.Format8bpp,                       // 8‑bit (256 colors)
                    HorizontalResolution = 150,                                   // DPI settings
                    VerticalResolution = 150
                };

                // Render the entire workbook to a single multi‑page TIFF file
                WorkbookRender renderer = new WorkbookRender(workbook, options);
                try
                {
                    renderer.ToImage(outputPath);
                }
                finally
                {
                    // Release resources explicitly
                    renderer.Dispose();
                }

                Console.WriteLine($"Successfully converted '{inputPath}' to 8‑bit TIFF at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
