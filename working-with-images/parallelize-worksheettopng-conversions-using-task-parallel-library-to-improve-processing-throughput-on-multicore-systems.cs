// Title: Convert Excel worksheets to PNG files in parallel using Aspose.Cells and TPL in C#
// Common Searches: C# Aspose.Cells convert each worksheet to PNG using Parallel.ForEach | How to speed up Excel sheet to PNG export with Task Parallel Library | Parallel PNG rendering of multiple worksheets with Aspose.Cells .NET | Best practice for multi‑core worksheet image conversion in Aspose.Cells | Save Excel worksheets as separate PNG files concurrently in C#
// Tags: parallel worksheet PNG export Aspose.Cells | TPL based Excel image conversion C# | SheetRender PNG rendering Aspose.Cells | OnePagePerSheet option for PNG Aspose.Cells | sanitize worksheet name for file path C#

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetToPngParallel
{
    // The sample validates command‑line arguments, loads an XLSX workbook with Aspose.Cells, configures ImageOrPrintOptions for PNG (OnePagePerSheet), and uses Parallel.ForEach to render each worksheet concurrently via SheetRender. It generates safe file names, writes each sheet as an individual PNG file to the target folder, and logs success or error per sheet.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorksheetToPngParallel <input.xlsx> <output_folder>");
                return;
            }

            string inputPath = args[0];
            string outputFolder = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Ensure output directory exists
                Directory.CreateDirectory(outputFolder);

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare image options (PNG)
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true // render each worksheet as a single page
                };

                // Process each worksheet in parallel
                Parallel.ForEach(workbook.Worksheets, worksheet =>
                {
                    try
                    {
                        // Create a SheetRender for the current worksheet
                        SheetRender renderer = new SheetRender(worksheet, imgOptions);

                        // Determine output file name (sanitize worksheet name)
                        string safeSheetName = GetSafeFileName(worksheet.Name);
                        string outputPath = Path.Combine(outputFolder, $"{safeSheetName}.png");

                        // Render the first (and only) page to PNG file
                        // Since OnePagePerSheet = true, page index 0 represents the whole sheet
                        renderer.ToImage(0, outputPath);

                        Console.WriteLine($"[Success] Worksheet \"{worksheet.Name}\" saved to \"{outputPath}\"");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[Error] Failed to render worksheet \"{worksheet.Name}\": {ex.Message}");
                    }
                });

                Console.WriteLine("All worksheets have been processed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
