// Title: Export the worksheet named "Chart" to a 96 DPI BMP image using Aspose.Cells for .NET
// Common Searches: how to save an Excel worksheet as a 96 dpi BMP file with Aspose.Cells in C# | Aspose.Cells C# export chart worksheet to bitmap with custom resolution | C# generate BMP image from a named worksheet using SheetRender and set DPI to 96 | export Excel sheet named Chart to BMP using Aspose.Cells ImageOrPrintOptions | set horizontal and vertical resolution to 96 DPI when rendering Excel to BMP in .NET
// Tags: Aspose.Cells BMP image export | ImageOrPrintOptions 96 DPI setting | SheetRender export specific worksheet | bitmap rendering of chart worksheet | OnePagePerSheet option for BMP output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExportChartWorksheetToBmp
{
    // The example loads an Excel workbook, finds the worksheet called "Chart", configures ImageOrPrintOptions for BMP format with 96 DPI horizontal and vertical resolution and OnePagePerSheet enabled, then uses SheetRender to create BMP files for the rendered page(s) in a designated output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Adjust as needed.
            const string inputFilePath = "input.xlsx";

            // Output folder for the generated BMP images.
            const string outputFolder = "BmpOutput";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFilePath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFilePath);

                // Find the worksheet named "Chart".
                Worksheet chartSheet = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (string.Equals(ws.Name, "Chart", StringComparison.OrdinalIgnoreCase))
                    {
                        chartSheet = ws;
                        break;
                    }
                }

                if (chartSheet == null)
                {
                    Console.Error.WriteLine("Error: Worksheet named \"Chart\" was not found in the workbook.");
                    return;
                }

                // Ensure the output directory exists.
                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                }

                // Configure image rendering options.
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    // Set the output image type to BMP.
                    ImageType = ImageType.Bmp,

                    // Set DPI to 96 for legacy compatibility.
                    HorizontalResolution = 96,
                    VerticalResolution = 96,

                    // Render the whole sheet on a single page (optional, but often desired for BMP export).
                    OnePagePerSheet = true
                };

                // Create a SheetRender object for the target worksheet.
                SheetRender sheetRender = new SheetRender(chartSheet, renderOptions);

                // Export each rendered page to a separate BMP file.
                // When OnePagePerSheet = true, there will be only one page.
                for (int pageIndex = 0; pageIndex < sheetRender.PageCount; pageIndex++)
                {
                    string outputFilePath = Path.Combine(outputFolder, $"Chart_page_{pageIndex + 1}.bmp");
                    sheetRender.ToImage(pageIndex, outputFilePath);
                    Console.WriteLine($"Page {pageIndex + 1} exported to \"{outputFilePath}\".");
                }

                // Clean up resources.
                sheetRender.Dispose();

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
