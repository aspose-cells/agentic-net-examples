using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // Needed for ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffZipDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust if you want to place files elsewhere
            string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "Output");
            string zipPath = Path.Combine(outputFolder, "WorkbookPages.zip");
            string multiPageTiffPath = Path.Combine(outputFolder, "WorkbookAllPages.tiff");

            try
            {
                // Ensure output directory exists
                Directory.CreateDirectory(outputFolder);

                // ------------------------------------------------------------
                // 1. Create a new workbook.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a new workbook
                Worksheet sheet = workbook.Worksheets[0];

                // Populate the worksheet with enough data to generate several pages
                for (int row = 0; row < 200; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // ------------------------------------------------------------
                // 2. Configure TIFF rendering options.
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Use Aspose.Cells.Drawing.ImageType
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // ------------------------------------------------------------
                // 3. Render each page to a separate TIFF stream and add to ZIP.
                // ------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                int pageCount = renderer.PageCount;

                Console.WriteLine($"Workbook will be rendered into {pageCount} TIFF page(s).");

                // Create the ZIP archive
                using (FileStream zipToCreate = new FileStream(zipPath, FileMode.Create))
                using (ZipArchive zipArchive = new ZipArchive(zipToCreate, ZipArchiveMode.Update))
                {
                    for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                    {
                        using (MemoryStream tiffStream = new MemoryStream())
                        {
                            // Render the specific page to the memory stream
                            renderer.ToImage(pageIndex, tiffStream);
                            tiffStream.Position = 0; // reset for reading

                            // Create a zip entry for this page
                            string entryName = $"Page_{pageIndex + 1}.tiff";
                            ZipArchiveEntry entry = zipArchive.CreateEntry(entryName, CompressionLevel.Optimal);

                            // Write the TIFF bytes into the zip entry
                            using (Stream entryStream = entry.Open())
                            {
                                tiffStream.CopyTo(entryStream);
                            }

                            Console.WriteLine($"Added {entryName} to ZIP.");
                        }
                    }
                }

                Console.WriteLine($"All pages zipped successfully to: {zipPath}");

                // ------------------------------------------------------------
                // 4. (Optional) Save a multi‑page TIFF for comparison.
                // ------------------------------------------------------------
                try
                {
                    // The ToTiff method creates a single multi‑page TIFF file.
                    renderer.ToTiff(multiPageTiffPath);
                    Console.WriteLine($"Multi‑page TIFF saved to: {multiPageTiffPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Failed to save multi‑page TIFF:");
                    Console.Error.WriteLine(ex.ToString());
                }
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}