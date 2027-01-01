// Title: Export an Excel workbook to a single TIFF file with 150 DPI resolution using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to TIFF with 150 DPI resolution | How to set horizontal and vertical DPI when rendering a workbook to TIFF in .NET | C# render entire workbook to a single TIFF image using ImageOrPrintOptions | Aspose.Cells ImageOrPrintOptions configure DPI and LZW compression for TIFF output | Generate high‑resolution TIFF from Excel with Aspose.Cells WorkbookRender
// Tags: Aspose.Cells workbook to TIFF conversion | ImageOrPrintOptions DPI configuration | WorkbookRender single TIFF export | TIFF LZW compression Aspose.Cells | C# export Excel with custom resolution

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace RenderWorkbookToTiff
{
    // The example loads an Excel file (or creates a simple workbook), sets ImageOrPrintOptions to TIFF format with 150 DPI horizontal and vertical resolution and optional LZW compression, and uses WorkbookRender to produce a single high‑resolution TIFF image at the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source Excel file. Change as needed.
                string inputPath = "input.xlsx";

                // Path for the generated TIFF file.
                string outputPath = "output.tiff";

                // Load the workbook. If the file does not exist, create a simple workbook.
                Workbook workbook;
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Cells["A1"].PutValue("Sample Data");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                    ws.Cells["B1"].PutValue(123);
                    ws.Cells["B2"].PutValue(456.78);
                }

                // Configure image rendering options.
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,          // Render to TIFF format.
                    HorizontalResolution = 150,          // 150 DPI horizontally.
                    VerticalResolution = 150,            // 150 DPI vertically.
                    TiffCompression = TiffCompression.CompressionLZW // Optional: LZW compression.
                };

                // Render the entire workbook to a single TIFF file.
                WorkbookRender renderer = new WorkbookRender(workbook, options);
                renderer.ToImage(outputPath);

                Console.WriteLine($"Workbook successfully rendered to TIFF at '{outputPath}' with 150 DPI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during rendering:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
