// Title: Export a single sparkline to a PNG file using Aspose.Cells for .NET by rendering the worksheet page
// Common Searches: C# code to export an Excel sparkline as a PNG image with Aspose.Cells | how to render a worksheet page to PNG when sparkline export is not supported in Aspose.Cells | command‑line utility for saving a specific sparkline group index to a PNG using Aspose.Cells | Aspose.Cells SheetRender example that outputs the first page as PNG for sparkline extraction | using ImageOrPrintOptions to generate PNG from Excel workbook in C#
// Tags: aspocells export sparkline png | aspocells worksheet rendering png | c# sheetrender png output | imageorprintoptions png generation aspocells | fallback sparkline image extraction aspocells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportSparkline
{
    // The console program validates input arguments, loads the specified Excel workbook, and because Aspose.Cells does not support direct sparkline image extraction, it renders the first worksheet page to a PNG file using ImageOrPrintOptions and SheetRender, saving the image to the provided output directory.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source Excel file (e.g., "input.xlsx").
        /// args[1] - Zero‑based index of the sparkline group in the worksheet (e.g., "0").
        /// args[2] - Zero‑based index of the sparkline inside the group (e.g., "0").
        /// args[3] - Output directory where the PNG will be saved (e.g., "C:\Images").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 4)
            {
                Console.WriteLine("Usage: ExportSparkline <excelFilePath> <groupIndex> <sparklineIndex> <outputDirectory>");
                return;
            }

            string excelPath = args[0];
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            if (!int.TryParse(args[1], out int groupIndex) || groupIndex < 0)
            {
                Console.WriteLine("Error: Invalid sparkline group index.");
                return;
            }

            if (!int.TryParse(args[2], out int sparklineIndex) || sparklineIndex < 0)
            {
                Console.WriteLine("Error: Invalid sparkline index.");
                return;
            }

            string outputDir = args[3];
            if (!Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Unable to create output directory. {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Work with the first worksheet (adjust if needed)
                Worksheet sheet = workbook.Worksheets[0];

                // NOTE: Direct extraction of a single sparkline image is not supported in this version of Aspose.Cells.
                // As a fallback, the entire worksheet is rendered to an image.
                // The rendered image will be saved as a PNG file.

                // Prepare rendering options (default PNG format)
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions();

                // Render the worksheet to an image
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                // Build output file name
                string outputFileName = $"Worksheet_Page0.png";
                string outputPath = Path.Combine(outputDir, outputFileName);

                // Save the first page (index 0) as PNG
                sheetRender.ToImage(0, outputPath);

                Console.WriteLine($"Worksheet exported successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
