// Title: Render an Excel workbook to a multi‑page TIFF using Aspose.Cells and capture it in a MemoryStream (C#)
// Common Searches: Aspose.Cells C# render workbook to multi-page TIFF in memory | How to convert an Excel file to a TIFF stream with Aspose.Cells .NET | Saving Aspose.Cells workbook as TIFF to a MemoryStream without writing a file | Render all worksheets to a single TIFF image stream using C# Aspose.Cells | Set LZW compression and 300 DPI when rendering Excel to TIFF with Aspose.Cells
// Tags: Aspose.Cells WorkbookRender to TIFF stream | ImageOrPrintOptions TIFF compression LZW C# | multi-page TIFF rendering from Excel | render all worksheets to single TIFF Aspose.Cells | memory stream TIFF output Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffRender
{
    // The example loads an existing workbook or creates a sample one, configures ImageOrPrintOptions for TIFF output with LZW compression, 24‑bit color depth, and 300 dpi resolution, then uses WorkbookRender to render the entire workbook into a MemoryStream as a multi‑page TIFF, resets the stream position, and finally writes the stream to a file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook.
                // -----------------------------------------------------------------
                Workbook workbook;

                // If a source file is supplied as the first argument, load it.
                // Otherwise, create a simple workbook with sample data.
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    Console.WriteLine($"Loading workbook from \"{args[0]}\"...");
                    workbook = new Workbook(args[0]);
                }
                else
                {
                    Console.WriteLine("No input file provided or file not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sample";

                    // Populate some data for visual verification.
                    sheet.Cells["A1"].PutValue("Aspose.Cells TIFF Rendering Demo");
                    sheet.Cells["A2"].PutValue(DateTime.Now);
                    sheet.Cells["A3"].PutValue(12345);
                    sheet.Cells["B1"].PutValue("Column B");
                    sheet.Cells["B2"].PutValue(3.14159);
                    sheet.Cells["B3"].PutValue("End of sample");
                }

                // -----------------------------------------------------------------
                // 2. Configure image rendering options for TIFF output.
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Target format (Aspose.Cells.Drawing.ImageType)
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = false                         // Render all sheets into a single multi‑page TIFF
                };

                // -----------------------------------------------------------------
                // 3. Render the entire workbook to a MemoryStream.
                // -----------------------------------------------------------------
                using (MemoryStream tiffStream = new MemoryStream())
                {
                    WorkbookRender renderer = null;
                    try
                    {
                        // WorkbookRender handles whole‑workbook rendering.
                        renderer = new WorkbookRender(workbook, renderOptions);
                        // The overload that accepts a Stream writes a multi‑page TIFF.
                        renderer.ToImage(tiffStream);
                    }
                    finally
                    {
                        // Ensure resources are released.
                        renderer?.Dispose();
                    }

                    // Reset the stream position for any subsequent read operations.
                    tiffStream.Position = 0;

                    // -----------------------------------------------------------------
                    // 4. Demonstrate further processing – here we simply save to a file.
                    // -----------------------------------------------------------------
                    string outputPath = "RenderedWorkbook.tiff";

                    // Ensure the directory exists (useful if a path is provided).
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    File.WriteAllBytes(outputPath, tiffStream.ToArray());

                    Console.WriteLine($"Workbook successfully rendered to TIFF. Output file: {outputPath}");
                    Console.WriteLine($"MemoryStream length: {tiffStream.Length} bytes.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during TIFF rendering: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
