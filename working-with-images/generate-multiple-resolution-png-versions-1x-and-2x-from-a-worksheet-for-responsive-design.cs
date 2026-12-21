// Title: Export Excel worksheet to standard (1x) and high‑resolution (2x) PNG images using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export worksheet to PNG at 96 dpi and 192 dpi for responsive web | How to generate retina (2x) PNG files from an Excel sheet using Aspose.Cells SheetRender | Create multiple resolution PNG images from an Excel workbook with Aspose.Cells in .NET | Export each page of an Excel worksheet as separate PNG files with different DPI using Aspose.Cells | Aspose.Cells C# render Excel sheet to 1x and 2x PNG assets for mobile devices
// Tags: SheetRender export PNG with custom DPI | Aspose.Cells generate multi‑resolution images | C# export Excel to 1x and 2x PNG | responsive image generation from worksheet | ImageOrPrintOptions set DPI for PNG output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsResponsiveImageExport
{
    // The sample loads an Excel workbook, selects the first worksheet, and uses Aspose.Cells' SheetRender together with ImageOrPrintOptions to create PNG files at 96 dpi (standard 1x) and 192 dpi (high‑resolution 2x). Each worksheet page is saved as a separate image with a resolution suffix, and the render objects are properly disposed with error handling for missing files and rendering issues.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel workbook.
            string inputFilePath = "input.xlsx";

            // Verify that the input file exists before proceeding.
            if (!File.Exists(inputFilePath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFilePath);

                // Use the first worksheet for rendering.
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Rendering worksheet: \"{worksheet.Name}\"");

                // -----------------------------------------------------------------
                // 1x (standard resolution) PNG generation
                // -----------------------------------------------------------------
                ImageOrPrintOptions options1x = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 96,
                    VerticalResolution = 96,
                    OnePagePerSheet = true
                };

                SheetRender render1x = null;
                try
                {
                    render1x = new SheetRender(worksheet, options1x);
                    Console.WriteLine($"1x rendering: total pages = {render1x.PageCount}");
                    for (int pageIndex = 0; pageIndex < render1x.PageCount; pageIndex++)
                    {
                        string outputPath = $"output_page_{pageIndex}_1x.png";
                        render1x.ToImage(pageIndex, outputPath);
                        Console.WriteLine($"Saved 1x image: {outputPath}");
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error during 1x rendering: {ex.Message}");
                }
                finally
                {
                    // SheetRender does not implement IDisposable, but it provides a Dispose method.
                    render1x?.Dispose();
                }

                // -----------------------------------------------------------------
                // 2x (high resolution) PNG generation
                // -----------------------------------------------------------------
                ImageOrPrintOptions options2x = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 192,
                    VerticalResolution = 192,
                    OnePagePerSheet = true
                };

                SheetRender render2x = null;
                try
                {
                    render2x = new SheetRender(worksheet, options2x);
                    Console.WriteLine($"2x rendering: total pages = {render2x.PageCount}");
                    for (int pageIndex = 0; pageIndex < render2x.PageCount; pageIndex++)
                    {
                        string outputPath = $"output_page_{pageIndex}_2x.png";
                        render2x.ToImage(pageIndex, outputPath);
                        Console.WriteLine($"Saved 2x image: {outputPath}");
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error during 2x rendering: {ex.Message}");
                }
                finally
                {
                    render2x?.Dispose();
                }

                Console.WriteLine("Image generation completed successfully.");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is reported to the console.
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
