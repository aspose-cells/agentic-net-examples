using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace TiffSizeValidator
{
    class Program
    {
        // Define the maximum allowed TIFF file size (in bytes). Example: 5 MB.
        private const long MaxTiffSizeBytes = 5L * 1024 * 1024;

        static void Main(string[] args)
        {
            // Path for the generated TIFF file.
            string outputTiffPath = Path.Combine(Path.GetTempPath(), "GeneratedOutput.tiff");

            try
            {
                // 1. Create a workbook and populate it with sample data.
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // Fill the sheet with enough data to produce a reasonably sized image.
                    for (int row = 0; row < 200; row++)
                    {
                        for (int col = 0; col < 10; col++)
                        {
                            sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // 2. Configure image rendering options for TIFF.
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Tiff,                     // Target format
                        TiffCompression = TiffCompression.CompressionLZW, // Use LZW compression
                        TiffColorDepth = ColorDepth.Format24bpp,        // 24‑bit color depth
                        HorizontalResolution = 300,                     // DPI
                        VerticalResolution = 300,
                        OnePagePerSheet = true                          // Render each sheet as a single page
                    };

                    // 3. Render the workbook to a TIFF file.
                    WorkbookRender renderer = null;
                    try
                    {
                        renderer = new WorkbookRender(workbook, imgOptions);
                        renderer.ToImage(outputTiffPath);
                    }
                    finally
                    {
                        // Ensure resources are released.
                        renderer?.Dispose();
                    }
                }

                // 4. Validate the generated file size.
                if (File.Exists(outputTiffPath))
                {
                    FileInfo tiffInfo = new FileInfo(outputTiffPath);
                    long fileSize = tiffInfo.Length;

                    Console.WriteLine($"TIFF file generated at: {outputTiffPath}");
                    Console.WriteLine($"File size: {fileSize} bytes");

                    if (fileSize > MaxTiffSizeBytes)
                    {
                        Console.WriteLine($"ERROR: TIFF file exceeds the maximum allowed size of {MaxTiffSizeBytes} bytes.");
                        // Optionally delete the oversized file.
                        // File.Delete(outputTiffPath);
                    }
                    else
                    {
                        Console.WriteLine("SUCCESS: TIFF file size is within the allowed limit.");
                    }
                }
                else
                {
                    Console.WriteLine("ERROR: TIFF file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here.
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup: ensure the file handle is released.
                // If you want to keep the file for further inspection, comment out the delete line.
                // if (File.Exists(outputTiffPath))
                // {
                //     File.Delete(outputTiffPath);
                // }
            }
        }
    }
}