using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace GenerateTiffThumbnail
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these as needed.
            const string workbookPath = "input.xlsx";                 // Source workbook to be rendered.
            const string tiffOutputPath = "workbook_pages.tiff";      // Full‑page TIFF generated from the workbook.
            const string thumbnailPath = "thumbnail.png";            // Desired thumbnail image.

            // Validate source workbook existence.
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);

                // ------------------------------------------------------------
                // 2. Render the entire workbook to a multi‑page TIFF file.
                // ------------------------------------------------------------
                ImageOrPrintOptions tiffOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                WorkbookRender wbRender = new WorkbookRender(workbook, tiffOptions);
                wbRender.ToImage(tiffOutputPath); // Saves the whole workbook as a TIFF.
                Console.WriteLine($"TIFF workbook generated at \"{tiffOutputPath}\".");

                // ------------------------------------------------------------
                // 3. Create a thumbnail of the first page of the generated TIFF.
                //    Render the first worksheet page directly to a PNG file.
                // ------------------------------------------------------------
                ImageOrPrintOptions thumbOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 96,
                    VerticalResolution = 96,
                    OnePagePerSheet = true   // Ensure only one page is rendered.
                };

                Worksheet firstSheet = workbook.Worksheets[0];
                SheetRender sheetRender = new SheetRender(firstSheet, thumbOptions);
                sheetRender.ToImage(0, thumbnailPath); // Render first page as PNG.
                Console.WriteLine($"Thumbnail of first page saved at \"{thumbnailPath}\".");

                // Clean up renderers.
                sheetRender.Dispose();
                wbRender.Dispose();
                workbook.Dispose();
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