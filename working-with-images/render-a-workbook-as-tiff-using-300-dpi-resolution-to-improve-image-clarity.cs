// Title: Convert an Excel workbook to a high‑resolution multi‑page TIFF (300 DPI) using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells render workbook to TIFF with 300 DPI resolution | How to export .xlsx to multi‑page TIFF using ImageOrPrintOptions in .NET | Set LZW compression and 24‑bit color depth when converting Excel to TIFF with Aspose.Cells | Generate high‑resolution TIFF from Excel file in C# Aspose.Cells example | Aspose.Cells C# code to save workbook as 300 DPI TIFF image
// Tags: Aspose.Cells ImageOrPrintOptions DPI configuration | Aspose.Cells multi-page TIFF export | C# Excel to TIFF conversion with LZW compression | high-resolution TIFF rendering Aspose.Cells | WorkbookRender TIFF output settings

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // Needed for ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffRender
{
    // This example loads an .xlsx workbook, configures ImageOrPrintOptions for TIFF output with 300 DPI horizontal and vertical resolution, LZW compression, and 24‑bit color depth, then uses WorkbookRender to create a single multi‑page TIFF file. It includes command‑line handling, default file paths, and basic error reporting.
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
                outputPath = Path.Combine(exeDir, "output.tiff");
                Console.WriteLine("Usage: AsposeCellsTiffRender.exe <input.xlsx> <output.tiff>");
                Console.WriteLine("No arguments supplied, using defaults:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure image rendering options
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Render as TIFF
                    HorizontalResolution = 300,                     // 300 DPI horizontal
                    VerticalResolution = 300,                       // 300 DPI vertical
                    TiffCompression = TiffCompression.CompressionLZW, // LZW compression
                    TiffColorDepth = ColorDepth.Format24bpp         // 24‑bit color depth
                };

                // Create a renderer for the whole workbook
                WorkbookRender renderer = new WorkbookRender(workbook, renderOptions);

                // Render the entire workbook to a single multi‑page TIFF file
                renderer.ToImage(outputPath);

                Console.WriteLine($"Successfully rendered '{inputPath}' to TIFF at 300 DPI.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during rendering:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
