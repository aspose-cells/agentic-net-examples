using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // For ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffRetryDemo
{
    // Simple implementation of IPageSavingCallback to log page processing.
    class ConsolePageSavingCallback : IPageSavingCallback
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
        // Maximum number of attempts for TIFF conversion.
        private const int MaxRetryAttempts = 3;

        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.tiff";

            try
            {
                ConvertToTiffWithRetry(inputPath, outputPath);
                Console.WriteLine($"TIFF conversion completed successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"TIFF conversion failed after {MaxRetryAttempts} attempts. Error: {ex.Message}");
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Converts an Excel workbook to a multi‑page TIFF file.
        /// The conversion is attempted up to <see cref="MaxRetryAttempts"/> times.
        /// </summary>
        /// <param name="inputFile">Path to the source .xlsx/.xls file.</param>
        /// <param name="outputFile">Path where the resulting .tiff will be saved.</param>
        private static void ConvertToTiffWithRetry(string inputFile, string outputFile)
        {
            if (!File.Exists(inputFile))
                throw new FileNotFoundException($"Input file not found: {inputFile}");

            // Load the workbook once; the same instance can be reused across attempts.
            Workbook workbook = new Workbook(inputFile);
            Worksheet worksheet = workbook.Worksheets[0]; // For demo, render the first sheet.

            // Configure rendering options for TIFF.
            ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Tiff,                     // Use Aspose.Cells.Drawing.ImageType
                TiffCompression = TiffCompression.CompressionLZW,
                HorizontalResolution = 300,
                VerticalResolution = 300,
                PageSavingCallback = new ConsolePageSavingCallback()
            };

            // Create the renderer.
            SheetRender renderer = new SheetRender(worksheet, renderOptions);

            // Retry loop.
            for (int attempt = 1; attempt <= MaxRetryAttempts; attempt++)
            {
                try
                {
                    Console.WriteLine($"Attempt {attempt} of {MaxRetryAttempts}: Rendering to TIFF...");
                    renderer.ToTiff(outputFile);
                    Console.WriteLine("Rendering succeeded.");
                    return; // Success, exit method.
                }
                catch (Exception ex) when (attempt < MaxRetryAttempts)
                {
                    // Log the failure and continue to the next attempt.
                    Console.Error.WriteLine($"Attempt {attempt} failed: {ex.Message}");
                    Console.Error.WriteLine("Retrying...");
                }
                catch
                {
                    // Last attempt failed; rethrow to be handled by the caller.
                    throw;
                }
            }
        }
    }
}