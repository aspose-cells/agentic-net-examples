using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

namespace AsposeCellsTiffZipDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output ZIP file
            string zipFilePath = "WorkbookPages.zip";

            // Temporary folder to store individual TIFF pages
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeTiffPages_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempFolder);

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a new workbook
                Worksheet sheet = workbook.Worksheets[0];

                // Populate the worksheet with sample data that spans multiple pages
                for (int row = 0; row < 200; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Row {row + 1}");
                    sheet.Cells[row, 1].PutValue(DateTime.Now.AddDays(row).ToShortDateString());
                    sheet.Cells[row, 2].PutValue(row * 10.5);
                }

                // Adjust page setup to force multiple pages when printed
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.FitToPagesWide = 1;   // one column per page width
                pageSetup.FitToPagesTall = 0;   // unlimited pages tall

                // ------------------------------------------------------------
                // 2. Configure TIFF rendering options
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Correct enum reference
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                    // Optional: set color depth if needed
                    // TiffColorDepth = ColorDepth.Format24bpp
                };

                // ------------------------------------------------------------
                // 3. Render each page of the worksheet to a separate TIFF file
                // ------------------------------------------------------------
                SheetRender sheetRender = new SheetRender(sheet, imgOptions);
                int pageCount = sheetRender.PageCount;
                Console.WriteLine($"Worksheet will be rendered into {pageCount} TIFF page(s).");

                for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                {
                    try
                    {
                        string pageFileName = Path.Combine(tempFolder, $"Page_{pageIndex + 1}.tiff");
                        sheetRender.ToImage(pageIndex, pageFileName);
                        Console.WriteLine($"Saved page {pageIndex + 1} to '{pageFileName}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Failed to render page {pageIndex + 1}: {ex.Message}");
                    }
                }

                // ------------------------------------------------------------
                // 4. Create a ZIP archive containing all generated TIFF pages
                // ------------------------------------------------------------
                // Ensure any existing ZIP is removed
                if (File.Exists(zipFilePath))
                {
                    File.Delete(zipFilePath);
                }

                using (ZipArchive zip = ZipFile.Open(zipFilePath, ZipArchiveMode.Create))
                {
                    foreach (string tiffFile in Directory.GetFiles(tempFolder, "*.tiff"))
                    {
                        string entryName = Path.GetFileName(tiffFile);
                        zip.CreateEntryFromFile(tiffFile, entryName);
                        Console.WriteLine($"Added '{entryName}' to ZIP archive.");
                    }
                }

                Console.WriteLine($"ZIP archive created successfully at '{Path.GetFullPath(zipFilePath)}'.");

                // ------------------------------------------------------------
                // 5. Clean up temporary TIFF files
                // ------------------------------------------------------------
                if (Directory.Exists(tempFolder))
                {
                    Directory.Delete(tempFolder, true);
                    Console.WriteLine("Temporary TIFF files cleaned up.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}