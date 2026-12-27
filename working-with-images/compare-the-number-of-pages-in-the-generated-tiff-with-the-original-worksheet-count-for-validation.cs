using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputTiffPath = "output.tiff";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input workbook file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the number of worksheets in the workbook
                int worksheetCount = workbook.Worksheets.Count;
                Console.WriteLine($"Workbook contains {worksheetCount} worksheet(s).");

                // Configure image/print options for TIFF rendering
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                    // Optional: set color depth if needed
                    // TiffColorDepth = ColorDepth.Format24bpp
                };

                // Render the entire workbook to a multi‑page TIFF file
                WorkbookRender renderer = new WorkbookRender(workbook, options);
                renderer.ToImage(outputTiffPath);
                Console.WriteLine($"Workbook rendered to TIFF file '{outputTiffPath}'.");

                // Verify that the TIFF file was created
                if (!File.Exists(outputTiffPath))
                {
                    Console.Error.WriteLine($"Error: TIFF file was not created at '{outputTiffPath}'.");
                    return;
                }

                // Use WorkbookPrintingPreview to obtain the total page count of the rendered TIFF
                WorkbookPrintingPreview preview = new WorkbookPrintingPreview(workbook, options);
                int tiffPageCount = preview.EvaluatedPageCount;
                Console.WriteLine($"Generated TIFF contains {tiffPageCount} page(s).");

                // Compare the counts
                if (tiffPageCount == worksheetCount)
                {
                    Console.WriteLine("Validation succeeded: TIFF page count matches worksheet count.");
                }
                else
                {
                    Console.WriteLine("Validation failed: TIFF page count does NOT match worksheet count.");
                    Console.WriteLine($"Difference: Worksheets = {worksheetCount}, TIFF pages = {tiffPageCount}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}