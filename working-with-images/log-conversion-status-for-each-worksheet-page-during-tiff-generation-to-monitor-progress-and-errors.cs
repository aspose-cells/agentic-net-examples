using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Needed for ImageType enum

class Program
{
    static void Main(string[] args)
    {
        const string inputPath = "input.xlsx";
        const string outputDir = "TiffOutput";

        // Ensure output directory exists
        Directory.CreateDirectory(outputDir);

        // Verify that the input workbook file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"[ERROR] Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook '{Path.GetFileName(inputPath)}' with {workbook.Worksheets.Count} worksheet(s).");

            // Process each worksheet
            for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
            {
                Worksheet worksheet = workbook.Worksheets[wsIndex];
                string sheetName = worksheet.Name;

                // Configure TIFF rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    PageSavingCallback = new TiffPageLogger(sheetName, outputDir)
                };

                try
                {
                    // Render the worksheet
                    SheetRender renderer = new SheetRender(worksheet, options);
                    int pageCount = renderer.PageCount;
                    Console.WriteLine($"Worksheet '{sheetName}' will be rendered to {pageCount} TIFF page(s).");

                    for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                    {
                        string tiffPath = Path.Combine(outputDir, $"{sheetName}_Page{pageIndex + 1}.tiff");
                        renderer.ToImage(pageIndex, tiffPath);
                    }

                    Console.WriteLine($"Completed rendering worksheet '{sheetName}'.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"[ERROR] Failed to render worksheet '{sheetName}': {ex.Message}");
                }
            }

            Console.WriteLine("All worksheets have been converted to TIFF successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"[ERROR] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {ex.GetType().Name}: {ex.Message}");
        }
    }

    // Callback that logs page‑level progress during TIFF generation
    private class TiffPageLogger : IPageSavingCallback
    {
        private readonly string _sheetName;
        private readonly string _outputDir;

        public TiffPageLogger(string sheetName, string outputDir)
        {
            _sheetName = sheetName;
            _outputDir = outputDir;
        }

        public void PageStartSaving(PageStartSavingArgs args)
        {
            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] START - Sheet: '{_sheetName}', Page: {args.PageIndex + 1}");
            // Example: skip pages conditionally
            // args.IsToOutput = ShouldSkipPage(args.PageIndex);
        }

        public void PageEndSaving(PageEndSavingArgs args)
        {
            Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] END   - Sheet: '{_sheetName}', Page: {args.PageIndex + 1}, HasMorePages: {args.HasMorePages}");
        }

        private bool ShouldSkipPage(int pageIndex)
        {
            // Placeholder logic – skip every third page
            return (pageIndex + 1) % 3 == 0;
        }
    }
}