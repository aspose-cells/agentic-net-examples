using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsResizeImage
{
    class Program
    {
        /// <summary>
        /// Resizes a worksheet image to 800x600 pixels and saves it as PNG.
        /// Usage: AsposeCellsResizeImage.exe <inputWorkbookPath> <outputImagePath>
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: AsposeCellsResizeImage.exe <inputWorkbookPath> <outputImagePath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook file not found at \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (you can change the index or name as needed)
                Worksheet sheet = workbook.Worksheets[0];

                // Configure image rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true // Render the whole sheet as a single page
                };

                // Set the desired output size to 800x600 pixels without preserving aspect ratio
                // The overload with three parameters allows us to control aspect ratio.
                options.SetDesiredSize(800, 600, false);

                // Create a SheetRender object with the worksheet and options
                SheetRender renderer = new SheetRender(sheet, options);

                // Render the first (and only) page to the specified PNG file
                renderer.ToImage(0, outputPath);

                Console.WriteLine($"Image successfully generated at \"{outputPath}\" with size 800x600 pixels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}