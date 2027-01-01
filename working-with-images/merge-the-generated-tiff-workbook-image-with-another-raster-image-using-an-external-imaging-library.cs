using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace MergeTiffWithRaster
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            const string workbookPath = "SampleWorkbook.xlsx";
            const string tiffOutputPath = "WorkbookImage.tiff";
            const string rasterImagePath = "OverlayImage.png";
            const string mergedOutputPath = "MergedResult.tiff";

            try
            {
                // ------------------------------------------------------------
                // 1. Create or load a workbook
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // If the sample workbook does not exist, create a simple one
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";
                    ws.Cells["A1"].PutValue("Aspose.Cells TIFF Merge Demo");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                    ws.Cells["B1"].PutValue("Value");
                    ws.Cells["B2"].PutValue(12345);
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Created sample workbook and saved to \"{workbookPath}\".");
                }

                // ------------------------------------------------------------
                // 2. Render the workbook (first worksheet) to a TIFF image (original)
                // ------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true // Render each sheet as a single page
                };

                WorkbookRender wbRender = new WorkbookRender(workbook, renderOptions);
                wbRender.ToImage(tiffOutputPath);
                Console.WriteLine($"Workbook rendered to TIFF at \"{tiffOutputPath}\".");

                // ------------------------------------------------------------
                // 3. Insert the raster image into the workbook (if it exists)
                // ------------------------------------------------------------
                if (File.Exists(rasterImagePath))
                {
                    try
                    {
                        byte[] overlayBytes = File.ReadAllBytes(rasterImagePath);
                        Worksheet ws = workbook.Worksheets[0];

                        // Add the picture at a chosen position (e.g., cell A10)
                        // Row index is zero‑based; column index is zero‑based.
                        int pictureRow = 9;   // Row 10
                        int pictureColumn = 0; // Column A

                        using (MemoryStream ms = new MemoryStream(overlayBytes))
                        {
                            ws.Pictures.Add(pictureRow, pictureColumn, ms);
                        }

                        Console.WriteLine($"Overlay image \"{rasterImagePath}\" inserted into worksheet.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to insert overlay image: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"Raster image \"{rasterImagePath}\" not found. Skipping overlay insertion.");
                }

                // ------------------------------------------------------------
                // 4. Render the workbook again to obtain the merged TIFF
                // ------------------------------------------------------------
                wbRender = new WorkbookRender(workbook, renderOptions);
                wbRender.ToImage(mergedOutputPath);
                Console.WriteLine($"Merged image saved to \"{mergedOutputPath}\".");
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