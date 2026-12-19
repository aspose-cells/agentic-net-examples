// Title: Set custom page margins in ImageOrPrintOptions before converting an Excel workbook to a multi‑page TIFF using Aspose.Cells (C#)
// Common Searches: Aspose.Cells C# set worksheet margins before TIFF export | How to adjust page margins when rendering Excel to TIFF with ImageOrPrintOptions | Generate multi‑page TIFF from workbook with custom margins using Aspose.Cells | ImageOrPrintOptions margin settings for TIFF conversion in C# | Apply 0.5 inch margins to all sheets before converting to TIFF with Aspose.Cells
// Tags: worksheet page margins Aspose.Cells | ImageOrPrintOptions TIFF conversion C# | custom margins before workbook rendering | multi-page TIFF generation Aspose.Cells | LZW compression TIFF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace SetCustomPageMarginsForTiff
{
    // The example loads or creates an Excel workbook, sets 0.5‑inch top, bottom, left, and right margins on each worksheet via PageSetup, configures ImageOrPrintOptions for TIFF output with LZW compression and 300 dpi resolution, and uses WorkbookRender to produce a multi‑page TIFF file, disposing the renderer after rendering.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the source workbook.
                //    If an input file is supplied via command line use it,
                //    otherwise create a simple workbook on the fly.
                // -----------------------------------------------------------------
                string inputPath = args.Length > 0 ? args[0] : "SampleInput.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook in memory.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";

                    // Populate some data so the rendered image is not empty
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["C1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["C2"].PutValue(0.5);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(5);
                    ws.Cells["C3"].PutValue(0.3);
                    ws.Cells["A4"].PutValue("Total");
                    ws.Cells["C4"].Formula = "=SUM(C2:C3)";
                    workbook.CalculateFormula();
                }

                // -----------------------------------------------------------------
                // 2. Set custom page margins (0.5 inch = 36 points) for each worksheet.
                // -----------------------------------------------------------------
                const double marginInPoints = 0.5 * 72; // 1 inch = 72 points
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.PageSetup.TopMargin = marginInPoints;
                    sheet.PageSetup.BottomMargin = marginInPoints;
                    sheet.PageSetup.LeftMargin = marginInPoints;
                    sheet.PageSetup.RightMargin = marginInPoints;
                }

                // -----------------------------------------------------------------
                // 3. Configure ImageOrPrintOptions for TIFF output.
                // -----------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Target format
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // -----------------------------------------------------------------
                // 4. Render the entire workbook to a multi‑page TIFF file.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithCustomMargins.tiff";
                Console.WriteLine($"Rendering workbook to TIFF with custom margins -> \"{outputPath}\"");

                WorkbookRender renderer = new WorkbookRender(workbook, options);
                try
                {
                    renderer.ToImage(outputPath);
                }
                finally
                {
                    // Ensure resources are released
                    renderer.Dispose();
                }

                Console.WriteLine("TIFF generation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
