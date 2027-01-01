// Title: Generate a multi‑page TIFF from the first three worksheets of an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create multi‑page TIFF from selected Excel sheets | How to export the first three worksheets of a workbook to a single TIFF image in .NET | Render specific worksheets to a multi‑page TIFF using Aspose.Cells WorkbookRender | C# copy worksheets and save as LZW compressed TIFF with Aspose.Cells | Generate 300 dpi multi‑page TIFF from Excel using Aspose.Cells rendering options
// Tags: WorkbookRender multi‑page TIFF export | ImageOrPrintOptions TIFF rendering settings | copy first three worksheets Aspose.Cells | LZW compression TIFF Aspose.Cells | 300 dpi TIFF output Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsMultiPageTiff
{
    // The example loads an Excel workbook, copies up to the first three worksheets into a new workbook, configures ImageOrPrintOptions for a 24‑bit LZW‑compressed TIFF at 300 dpi, and uses WorkbookRender to render all pages of the prepared workbook into a single multi‑page TIFF file, reporting the output location and total page count.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Adjust as needed or pass as a command‑line argument.
            string sourcePath = args.Length > 0 ? args[0] : "input.xlsx";

            // Path for the generated multi‑page TIFF.
            string outputPath = "output_multi_page.tiff";

            try
            {
                // Validate source file existence.
                if (!File.Exists(sourcePath))
                {
                    Console.Error.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                    return;
                }

                // Load the original workbook.
                Workbook sourceWorkbook = new Workbook(sourcePath);

                // Prepare a new workbook that will contain only the first three worksheets.
                Workbook tiffWorkbook = new Workbook();

                // Remove the default sheet that comes with a new workbook.
                tiffWorkbook.Worksheets.Clear();

                // Determine how many sheets we can copy (max 3 or total sheet count).
                int sheetsToCopy = Math.Min(3, sourceWorkbook.Worksheets.Count);

                for (int i = 0; i < sheetsToCopy; i++)
                {
                    // Copy the worksheet by name into the new workbook.
                    // AddCopy creates a copy of the specified sheet in the target workbook.
                    tiffWorkbook.Worksheets.AddCopy(sourceWorkbook.Worksheets[i].Name);
                }

                // Configure image rendering options for TIFF output.
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Output format.
                    TiffCompression = TiffCompression.CompressionLZW, // LZW compression for reasonable size.
                    TiffColorDepth = ColorDepth.Format24bpp,        // 24‑bit color depth.
                    HorizontalResolution = 300,                     // Optional: higher DPI for better quality.
                    VerticalResolution = 300
                };

                // Create a renderer for the prepared workbook.
                WorkbookRender renderer = new WorkbookRender(tiffWorkbook, renderOptions);

                // Render the entire workbook (all its pages) to a multi‑page TIFF file.
                renderer.ToImage(outputPath);

                Console.WriteLine($"Multi‑page TIFF successfully created at '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine($"Total pages rendered: {renderer.PageCount}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
