using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgRasterizationExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PNG image
            const string inputPath = "input.xlsx";
            const string outputPath = "output.png";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook that contains an SVG image (or any other content)
                Workbook workbook = new Workbook(inputPath);

                // Choose the worksheet you want to rasterize.
                Worksheet sheet = workbook.Worksheets[0];

                // Configure rendering options
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,          // Use the correct enum from Aspose.Cells.Drawing
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Create a SheetRender object for the selected worksheet
                SheetRender renderer = new SheetRender(sheet, renderOptions);
                try
                {
                    // Render each page (usually only one page because OnePagePerSheet = true)
                    for (int pageIndex = 0; pageIndex < renderer.PageCount; pageIndex++)
                    {
                        string pageOutputPath = renderer.PageCount == 1
                            ? outputPath
                            : Path.GetFileNameWithoutExtension(outputPath) + $"_page{pageIndex}" + Path.GetExtension(outputPath);

                        // Render the page directly to a file
                        renderer.ToImage(pageIndex, pageOutputPath);
                        Console.WriteLine($"Rendered page {pageIndex + 1}/{renderer.PageCount} to \"{pageOutputPath}\"");
                    }
                }
                finally
                {
                    // Release rendering resources
                    renderer.Dispose();
                }

                Console.WriteLine("Rasterization completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during rasterization:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}