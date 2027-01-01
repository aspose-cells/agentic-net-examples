// Title: How to convert a full Excel workbook to a multi‑page TIFF using Aspose.Cells for .NET with default rendering options
// Common Searches: c# convert excel workbook to multi page tiff with Aspose.Cells default options | aspnet generate multi page tiff from entire workbook using Aspose.Cells | export all worksheets to a single tiff file in C# with Aspose.Cells | default ImageOrPrintOptions tiff conversion example Aspose.Cells | render workbook as multi page tiff without custom settings Aspose.Cells
// Tags: Aspose.Cells workbook multi-page TIFF conversion | ImageOrPrintOptions default TIFF rendering | WorkbookRender render all worksheets | C# generate multi-page TIFF from Excel | Aspose.Cells multi-page image export

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToMultiPageTiff
{
    // The sample loads an Excel workbook, sets ImageOrPrintOptions.ImageType to Tiff while leaving all other options at their defaults, creates a WorkbookRender for the whole workbook, and calls ToImage to produce a multi‑page TIFF file, reporting the rendered page count and handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.tiff";

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Create image/print options with default settings for TIFF
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff
                    // No other properties are set; defaults will be used
                };

                // Create a renderer for the whole workbook
                WorkbookRender renderer = new WorkbookRender(workbook, options);

                // Render the entire workbook to a multi‑page TIFF file
                renderer.ToImage(outputPath);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to multi‑page TIFF \"{outputPath}\".");
                Console.WriteLine($"Total pages rendered: {renderer.PageCount}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
