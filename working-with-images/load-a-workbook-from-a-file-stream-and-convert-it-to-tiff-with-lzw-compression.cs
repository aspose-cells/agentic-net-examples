// Title: Convert an Excel workbook to a LZW‑compressed TIFF from a FileStream using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert Excel file to TIFF with LZW compression from a stream | How to render a workbook to a high‑resolution LZW TIFF using Aspose.Cells | Load Excel workbook from FileStream and export as TIFF with custom DPI in .NET | Aspose.Cells WorkbookRender ToImage LZW TIFF example | Saving Excel as 300 DPI LZW compressed TIFF using Aspose.Cells C#
// Tags: Aspose.Cells WorkbookRender to TIFF | LZW compression with ImageOrPrintOptions | FileStream workbook loading Aspose.Cells | high resolution TIFF export Aspose.Cells | C# Excel to TIFF conversion Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffLzwDemo
{
    // The sample program reads an Excel file via a read‑only FileStream, loads it into an Aspose.Cells Workbook, configures ImageOrPrintOptions for TIFF output with LZW compression and 300 DPI resolution, and uses WorkbookRender to generate a single TIFF image. It handles command‑line arguments, ensures output directories exist, disposes resources properly, and reports success or any conversion errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsTiffLzwDemo <input_excel_file> <output_tiff_file>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            try
            {
                // Open the Excel file as a read‑only stream.
                using (FileStream inputStream = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
                {
                    // Load the workbook from the stream.
                    using (Workbook workbook = new Workbook(inputStream))
                    {
                        // Configure image rendering options for TIFF with LZW compression.
                        ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                        {
                            ImageType = ImageType.Tiff,                         // Output format
                            TiffCompression = TiffCompression.CompressionLZW, // LZW compression
                            HorizontalResolution = 300,                        // Optional: higher DPI
                            VerticalResolution = 300
                        };

                        // Render the entire workbook to a single TIFF file.
                        WorkbookRender renderer = new WorkbookRender(workbook, renderOptions);
                        try
                        {
                            renderer.ToImage(outputPath);
                        }
                        finally
                        {
                            // Explicitly release resources used by the renderer.
                            renderer.Dispose();
                        }

                        Console.WriteLine($"Successfully converted \"{inputPath}\" to TIFF with LZW compression.");
                        Console.WriteLine($"Output file: {outputPath}");
                    }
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
}
