using System;
using System.IO;
using System.Threading;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // For ImageType enum
using Aspose.Cells.Rendering;       // For rendering options and callbacks

namespace AsposeCellsTiffRetryDemo
{
    // Custom callback to log page saving events
    public class ConsolePageSavingCallback : IPageSavingCallback
    {
        public void PageStartSaving(PageStartSavingArgs args)
        {
            Console.WriteLine($"[Callback] Starting to save page {args.PageIndex + 1} (IsToOutput = {args.IsToOutput})");
            // Example: you could skip pages by setting args.IsToOutput = false;
        }

        public void PageEndSaving(PageEndSavingArgs args)
        {
            Console.WriteLine($"[Callback] Finished saving page {args.PageIndex + 1} (HasMorePages = {args.HasMorePages})");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "sample.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.tiff";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            // Load workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Verify that at least one worksheet exists
            if (workbook.Worksheets.Count == 0)
            {
                Console.WriteLine("Error: Workbook contains no worksheets.");
                return;
            }

            // Prepare rendering options
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = ImageType.Tiff,
                TiffCompression = TiffCompression.CompressionLZW,
                TiffColorDepth = ColorDepth.Format24bpp,
                HorizontalResolution = 300,
                VerticalResolution = 300,
                PageSavingCallback = new ConsolePageSavingCallback()
            };

            // Choose the first worksheet for conversion (you can adapt as needed)
            Worksheet sheet = workbook.Worksheets[0];
            SheetRender renderer = new SheetRender(sheet, options);

            // Retry logic: up to 3 attempts
            const int maxAttempts = 3;
            int attempt = 0;
            bool success = false;

            while (attempt < maxAttempts && !success)
            {
                attempt++;
                try
                {
                    Console.WriteLine($"Attempt {attempt} to convert worksheet \"{sheet.Name}\" to TIFF...");
                    // Render all pages to a single multi‑page TIFF file
                    renderer.ToTiff(outputPath);
                    Console.WriteLine($"TIFF conversion succeeded on attempt {attempt}. Output saved to \"{outputPath}\".");
                    success = true;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Attempt {attempt} failed: {ex.Message}");
                    if (attempt >= maxAttempts)
                    {
                        Console.WriteLine("Maximum retry attempts reached. Conversion aborted.");
                        Environment.Exit(1);
                    }
                    else
                    {
                        // Optional back‑off before retrying
                        int delayMs = 500 * attempt;
                        Console.WriteLine($"Waiting {delayMs} ms before next attempt...");
                        Thread.Sleep(delayMs);
                    }
                }
            }

            // Additional processing can be placed here if needed
        }
    }
}