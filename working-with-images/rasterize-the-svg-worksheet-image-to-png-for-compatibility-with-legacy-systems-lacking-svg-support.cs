// Title: Convert Excel worksheet SVG graphics to high‑resolution PNG images using Aspose.Cells for .NET (C#)
// Common Searches: c# export Excel worksheet as PNG when it contains SVG graphics with Aspose.Cells | asp.net rasterize SVG objects in an Excel file to PNG using Aspose.Cells | generate PNG files for each sheet page of a workbook with Aspose.Cells C# | set 300 dpi PNG output while rendering Excel sheets via Aspose.Cells | save Excel worksheet images as PNG for legacy systems that lack SVG support
// Tags: SheetRender PNG export | ImageOrPrintOptions resolution setting | Excel to PNG rasterization Aspose.Cells | worksheet SVG rasterization C# | high‑dpi PNG generation from Excel

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgRasterizationDemo
{
    // The sample loads an Excel workbook, configures ImageOrPrintOptions to produce PNG images at 300 dpi, and uses SheetRender to rasterize each worksheet (including any embedded SVG graphics) into one or more PNG files. It creates an output folder, sanitizes sheet names for file safety, and writes each rendered page as a separate PNG, handling missing files or directory errors with console messages.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – Path to the source Excel file.
        /// args[1] (optional) – Output directory for generated PNG files.
        /// </param>
        static void Main(string[] args)
        {
            // Determine input and output locations
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputDir = args.Length > 1 ? args[1] : "output_png";

            Console.WriteLine($"Input workbook: {inputPath}");
            Console.WriteLine($"Output directory: {outputDir}");

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: Unable to create output directory \"{outputDir}\". {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure rendering options for PNG output
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    // Set the desired image type to PNG
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,

                    // One page per sheet simplifies file naming; set to true if you want each sheet as a single image
                    OnePagePerSheet = false,

                    // Optional: set resolution (dpi) for higher quality rasterization
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Iterate through each worksheet
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    string sheetName = sheet.Name;

                    // Create a SheetRender for the current worksheet
                    SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                    int pageCount = sheetRender.PageCount;
                    Console.WriteLine($"Rendering sheet \"{sheetName}\" ({sheetIndex}) – {pageCount} page(s).");

                    // Render each page to a separate PNG file
                    for (int page = 0; page < pageCount; page++)
                    {
                        string safeSheetName = MakeFileSystemSafe(sheetName);
                        string outputFile = Path.Combine(outputDir, $"{safeSheetName}_Page{page + 1}.png");

                        // Render the page directly to a file
                        sheetRender.ToImage(page, outputFile);
                        Console.WriteLine($"  Saved: {outputFile}");
                    }

                    // Dispose the renderer to free resources
                    sheetRender.Dispose();
                }

                Console.WriteLine("Rasterization completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
