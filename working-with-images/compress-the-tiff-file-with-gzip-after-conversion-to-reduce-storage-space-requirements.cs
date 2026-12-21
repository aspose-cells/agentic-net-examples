// Title: Compress a TIFF image generated from an Excel worksheet with GZip using Aspose.Cells in C#
// Common Searches: how to render an Excel worksheet to a TIFF file and then gzip it in C# | Aspose.Cells C# export worksheet as TIFF with LZW and compress with GZip | C# code to convert Excel to TIFF and reduce file size using GZipStream | store Excel-generated TIFF images in .gz format with Aspose.Cells | optimize storage of TIFF images created from Excel by applying GZip compression
// Tags: Aspose.Cells render worksheet to TIFF | TIFF LZW compression using ImageOrPrintOptions | GZipStream compress TIFF file in .NET | reduce storage size of Excel-generated images | C# export Excel to compressed TIFF

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffGzipCompression
{
    // The example loads an Excel workbook, uses Aspose.Cells SheetRender with ImageOrPrintOptions to export the first worksheet as a 300 dpi TIFF image compressed with LZW, then reads the TIFF and creates a GZip‑compressed .gz file via GZipStream, providing a compact storage solution for Excel‑derived images.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string excelPath = "input.xlsx";
            string tiffPath = "output.tiff";
            string gzPath = "output.tiff.gz";

            try
            {
                // Verify source Excel file exists
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file \"{excelPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // render first worksheet

                // Set image options for TIFF output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                 // specify TIFF format
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the first page of the worksheet to a TIFF file
                SheetRender renderer = new SheetRender(worksheet, imgOptions);
                renderer.ToImage(0, tiffPath);
                Console.WriteLine($"TIFF file created: {tiffPath}");

                // Verify the TIFF file was created before compression
                if (!File.Exists(tiffPath))
                {
                    Console.WriteLine($"Error: TIFF file \"{tiffPath}\" not found for compression.");
                    return;
                }

                // Compress the TIFF file using GZip
                using (FileStream originalFile = File.OpenRead(tiffPath))
                using (FileStream compressedFile = File.Create(gzPath))
                using (GZipStream gzipStream = new GZipStream(compressedFile, CompressionLevel.Optimal))
                {
                    originalFile.CopyTo(gzipStream);
                }

                Console.WriteLine($"GZip compression completed: {gzPath}");

                // Optionally delete the intermediate TIFF if only the compressed version is needed
                // File.Delete(tiffPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
