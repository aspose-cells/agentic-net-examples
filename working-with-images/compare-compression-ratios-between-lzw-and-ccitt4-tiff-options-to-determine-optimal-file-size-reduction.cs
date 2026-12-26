using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace TiffCompressionComparison
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Change as needed.
            string sourcePath = "SampleData.xlsx";

            // Ensure the source workbook exists; if not, create a simple one.
            if (!File.Exists(sourcePath))
            {
                CreateSampleWorkbook(sourcePath);
                Console.WriteLine($"Created sample workbook at '{sourcePath}'.");
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook '{sourcePath}': {ex.Message}");
                return;
            }

            // Prepare output file names.
            string lzwPath = "Output_LZW.tiff";
            string ccitt4Path = "Output_CCITT4.tiff";

            // Render with LZW compression.
            WorkbookRender lzwRenderer = null;
            try
            {
                var lzwOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    // For LZW we can keep default color depth (e.g., 24‑bit) to see realistic size.
                    TiffColorDepth = ColorDepth.Format24bpp
                };

                lzwRenderer = new WorkbookRender(workbook, lzwOptions);
                lzwRenderer.ToImage(lzwPath);
                Console.WriteLine($"LZW TIFF saved to '{lzwPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during LZW TIFF rendering: {ex.Message}");
                return;
            }
            finally
            {
                lzwRenderer?.Dispose();
            }

            // Render with CCITT4 compression.
            WorkbookRender ccitt4Renderer = null;
            try
            {
                var ccitt4Options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionCCITT4,
                    // CCITT4 forces 1‑bpp, TiffColorDepth is ignored.
                    TiffColorDepth = ColorDepth.Format1bpp
                };

                ccitt4Renderer = new WorkbookRender(workbook, ccitt4Options);
                ccitt4Renderer.ToImage(ccitt4Path);
                Console.WriteLine($"CCITT4 TIFF saved to '{ccitt4Path}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during CCITT4 TIFF rendering: {ex.Message}");
                return;
            }
            finally
            {
                ccitt4Renderer?.Dispose();
            }

            // Compare file sizes.
            try
            {
                long lzwSize = new FileInfo(lzwPath).Length;
                long ccitt4Size = new FileInfo(ccitt4Path).Length;

                Console.WriteLine();
                Console.WriteLine("=== Compression Size Comparison ===");
                Console.WriteLine($"LZW TIFF size    : {lzwSize:N0} bytes");
                Console.WriteLine($"CCITT4 TIFF size : {ccitt4Size:N0} bytes");

                if (lzwSize < ccitt4Size)
                {
                    Console.WriteLine("LZW provides a smaller file.");
                }
                else if (ccitt4Size < lzwSize)
                {
                    Console.WriteLine("CCITT4 provides a smaller file.");
                }
                else
                {
                    Console.WriteLine("Both compressions resulted in identical file sizes.");
                }

                double ratio = (double)lzwSize / ccitt4Size;
                Console.WriteLine($"Size ratio (LZW / CCITT4) = {ratio:F3}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to compare file sizes: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for testing.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            var wb = new Workbook();
            var ws = wb.Worksheets[0];

            // Populate a 100‑row by 10‑column grid with random numbers.
            var rand = new Random();
            for (int row = 0; row < 100; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    ws.Cells[row, col].PutValue(rand.NextDouble() * 1000);
                }
            }

            // Add some formatted text to increase visual complexity.
            ws.Cells["A1"].PutValue("Compression Test");
            var style = ws.Cells["A1"].GetStyle();
            style.Font.IsBold = true;
            style.Font.Size = 14;
            ws.Cells["A1"].SetStyle(style);

            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}