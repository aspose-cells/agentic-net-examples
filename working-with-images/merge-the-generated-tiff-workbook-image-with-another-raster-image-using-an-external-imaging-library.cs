using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace MergeTiffWithRaster
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook (e.g., input.xlsx)
        ///   2. Path to the raster image to merge (e.g., logo.png)
        ///   3. Path for the merged output image (e.g., merged_output.tiff)
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: MergeTiffWithRaster <excelPath> <rasterImagePath> <outputPath>");
                return;
            }

            string excelPath = args[0];
            string rasterPath = args[1];
            string outputPath = args[2];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            if (!File.Exists(rasterPath))
            {
                Console.WriteLine($"Error: Raster image file not found at '{rasterPath}'.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook workbook = new Workbook(excelPath);

                // Add a new worksheet to hold the raster image
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet rasterSheet = workbook.Worksheets[sheetIndex];
                rasterSheet.Name = "RasterImage";

                // Insert the raster image at the top‑left corner of the new sheet
                rasterSheet.Pictures.Add(0, 0, rasterPath);

                // Configure rendering options for a multi‑page TIFF
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the entire workbook (including the raster image) to a TIFF file
                WorkbookRender wbRender = new WorkbookRender(workbook, renderOptions);
                wbRender.ToImage(outputPath);
                wbRender.Dispose();

                Console.WriteLine($"Successfully merged images. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}