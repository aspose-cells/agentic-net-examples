using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // For ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsTiffMemoryLogger
{
    // Custom callback to log page saving events (optional, but demonstrates usage of IPageSavingCallback)
    class ConsolePageSavingCallback : IPageSavingCallback
    {
        public void PageStartSaving(PageStartSavingArgs args)
        {
            Console.WriteLine($"[PageStart] Worksheet page {args.PageIndex + 1}/{args.PageCount}");
            // Example: skip first page if needed
            // args.IsToOutput = args.PageIndex != 0;
        }

        public void PageEndSaving(PageEndSavingArgs args)
        {
            Console.WriteLine($"[PageEnd] Worksheet page {args.PageIndex + 1} completed. More pages: {args.HasMorePages}");
        }
    }

    class Program
    {
        /// <summary>
        /// Returns the current process memory usage (managed heap) in bytes.
        /// Forces a full garbage collection to get a more stable measurement.
        /// </summary>
        private static long GetManagedMemory()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            return GC.GetTotalMemory(forceFullCollection: true);
        }

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Input handling
            // ------------------------------------------------------------
            string inputFilePath;
            string outputFolder;

            if (args.Length >= 1 && File.Exists(args[0]))
            {
                inputFilePath = args[0];
            }
            else
            {
                Console.WriteLine("Usage: AsposeCellsTiffMemoryLogger <input.xlsx> [outputFolder]");
                Console.WriteLine("No valid input file supplied. Exiting.");
                return;
            }

            if (args.Length >= 2)
            {
                outputFolder = args[1];
            }
            else
            {
                // Default output folder next to the executable
                outputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TiffOutput");
            }

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory '{outputFolder}': {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // Load workbook
            // ------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputFilePath);
                Console.WriteLine($"Workbook loaded: '{inputFilePath}'");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // Record memory before conversion
            // ------------------------------------------------------------
            long memoryBefore = GetManagedMemory();
            Console.WriteLine($"Managed memory before TIFF conversion: {memoryBefore / 1024.0 / 1024.0:F2} MB");

            // ------------------------------------------------------------
            // Convert each worksheet to a separate TIFF file
            // ------------------------------------------------------------
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Prepare rendering options
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    PageSavingCallback = new ConsolePageSavingCallback()
                };

                // Create renderer for the current worksheet
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                // Build output file name
                string safeSheetName = string.Join("_", sheet.Name.Split(Path.GetInvalidFileNameChars()));
                string outputFilePath = Path.Combine(outputFolder, $"{safeSheetName}.tiff");

                try
                {
                    // Render all pages of the worksheet to a multi‑page TIFF file
                    sheetRender.ToTiff(outputFilePath);
                    Console.WriteLine($"Worksheet '{sheet.Name}' rendered to TIFF: {outputFilePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to render worksheet '{sheet.Name}': {ex.Message}");
                }
            }

            // ------------------------------------------------------------
            // Record memory after conversion
            // ------------------------------------------------------------
            long memoryAfter = GetManagedMemory();
            Console.WriteLine($"Managed memory after TIFF conversion: {memoryAfter / 1024.0 / 1024.0:F2} MB");

            // ------------------------------------------------------------
            // Report delta
            // ------------------------------------------------------------
            long delta = memoryAfter - memoryBefore;
            double deltaMb = delta / 1024.0 / 1024.0;
            Console.WriteLine($"Memory increase due to conversion: {deltaMb:F2} MB ({delta} bytes)");

            // ------------------------------------------------------------
            // Optional: force final cleanup before program exit
            // ------------------------------------------------------------
            GC.Collect();
            GC.WaitForPendingFinalizers();

            Console.WriteLine("Processing completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}