// Title: Generate 1x and 2x PNG images from each Excel worksheet page using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells render worksheet pages to PNG at 150 DPI and 300 DPI | How to create responsive PNG assets from Excel sheets with Aspose.Cells | Export each sheet page as separate PNG files with custom DPI in .NET | Save Excel worksheet pages as high‑resolution PNG images using SheetRender | Command‑line tool to convert an Excel workbook to 1x and 2x PNG files in C# | Sanitize Excel sheet names for safe PNG file output using Aspose.Cells
// Tags: SheetRender DPI configuration for PNG output | ImageOrPrintOptions high‑resolution PNG generation | Excel to responsive PNG conversion in .NET | file name sanitization for Excel sheet exports | batch PNG export of all workbook worksheets

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsResponsivePng
{
    // The console application validates input arguments, loads an Excel workbook with Aspose.Cells, iterates through every worksheet, and uses SheetRender together with ImageOrPrintOptions to export each worksheet page as separate PNG files at 150 DPI (1x) and 300 DPI (2x). Filenames are built from a sanitized sheet name, page index, and resolution suffix, and all images are saved to a configurable output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Input Excel file path is required.");
                Console.WriteLine("Usage: AsposeCellsResponsivePng.exe <input.xlsx> [outputFolder]");
                return;
            }

            string inputPath = args[0];

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output folder (default is a subfolder named "PngOutputs")
            string outputFolder = args.Length >= 2
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "PngOutputs");

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output directory \"{outputFolder}\". {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                int sheetCount = workbook.Worksheets.Count;

                // Process each worksheet
                for (int i = 0; i < sheetCount; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string sheetNameSanitized = SanitizeFileName(sheet.Name);

                    // Render at standard resolution (1x, e.g., 150 DPI)
                    RenderWorksheetPages(sheet, sheetNameSanitized, outputFolder, 150, "1x");

                    // Render at high resolution (2x, e.g., 300 DPI)
                    RenderWorksheetPages(sheet, sheetNameSanitized, outputFolder, 300, "2x");
                }

                Console.WriteLine($"PNG images have been generated in \"{outputFolder}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void RenderWorksheetPages(Worksheet sheet, string sheetBaseName, string outputFolder, int dpi, string suffix)
        {
            // Configure image rendering options
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                HorizontalResolution = dpi,
                VerticalResolution = dpi,
                OnePagePerSheet = false // Render each page separately
            };

            SheetRender renderer = null;
            try
            {
                // Create the SheetRender object (does not implement IDisposable)
                renderer = new SheetRender(sheet, options);
                int pageCount = renderer.PageCount;

                // Render each page to a separate PNG file
                for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                {
                    string fileName = $"{sheetBaseName}_page{pageIndex + 1}_{suffix}.png";
                    string fullPath = Path.Combine(outputFolder, fileName);

                    try
                    {
                        renderer.ToImage(pageIndex, fullPath);
                        Console.WriteLine($"Saved: {fullPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to render page {pageIndex + 1} of sheet \"{sheet.Name}\" at {dpi} DPI. {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating SheetRender for sheet \"{sheet.Name}\": {ex.Message}");
            }
            finally
            {
                // Release resources explicitly if the renderer was created
                renderer?.Dispose();
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string SanitizeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
