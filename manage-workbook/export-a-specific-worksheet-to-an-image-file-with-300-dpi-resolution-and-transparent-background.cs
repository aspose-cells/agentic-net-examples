// Title: How to export a selected worksheet to a high‑resolution PNG with transparent background using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export specific sheet to PNG with 300 DPI and transparent background | Render an Excel worksheet as a high‑resolution PNG image using Aspose.Cells .NET | Set transparent background when converting an Excel sheet to an image with Aspose.Cells | Use ImageOrPrintOptions to create a 300 DPI PNG from a worksheet in C# | Export a worksheet by name or index to PNG via Aspose.Cells command‑line tool
// Tags: export worksheet to png aspnet cells | imageorprintoptions transparent background | sheetrender toimage high resolution | select worksheet by name aspnet cells | 300 dpi png export aspnet cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // For ImageType enum

namespace ExportWorksheetToImage
{
    // The example loads an Excel workbook, selects a worksheet by name or numeric index supplied on the command line, configures ImageOrPrintOptions for PNG format with Transparent set to true and both horizontal and vertical resolutions at 300 DPI, and uses SheetRender to render the first page of the worksheet to the specified output file. It also includes validation for input file existence and output directory creation.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the input Excel file
            // 1 - Worksheet name (or index if numeric)
            // 2 - Path for the output image file (PNG recommended for transparency)
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: ExportWorksheetToImage <input.xlsx> <worksheetNameOrIndex> <output.png>");
                return;
            }

            string inputPath = args[0];
            string worksheetIdentifier = args[1];
            string outputPath = args[2];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Determine the worksheet to export
                Worksheet worksheet = null;
                if (int.TryParse(worksheetIdentifier, out int sheetIndex))
                {
                    if (sheetIndex < 0 || sheetIndex >= workbook.Worksheets.Count)
                    {
                        Console.WriteLine($"Error: Worksheet index {sheetIndex} is out of range. Workbook contains {workbook.Worksheets.Count} worksheets.");
                        return;
                    }
                    worksheet = workbook.Worksheets[sheetIndex];
                }
                else
                {
                    // Attempt to get worksheet by name
                    worksheet = workbook.Worksheets[worksheetIdentifier];
                    if (worksheet == null)
                    {
                        Console.WriteLine($"Error: Worksheet named \"{worksheetIdentifier}\" not found in the workbook.");
                        return;
                    }
                }

                // Configure image rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,      // PNG supports transparency
                    Transparent = true,             // Enable transparent background
                    HorizontalResolution = 300,     // 300 DPI horizontally
                    VerticalResolution = 300        // 300 DPI vertically
                };

                // Render the worksheet to an image (page index 0)
                SheetRender renderer = new SheetRender(worksheet, options);
                renderer.ToImage(0, outputPath);

                Console.WriteLine($"Worksheet \"{worksheet.Name}\" exported successfully to \"{outputPath}\" with 300 DPI and transparent background.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
