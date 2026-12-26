using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // For ImageType enum

namespace AsposeCellsPngExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input Excel file (adjust path as needed)
            string inputFile = "input.xlsx";

            // Define output directory (adjust path as needed)
            string outputDir = "output";

            try
            {
                // Validate input file
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Ensure output directory exists
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet

                // Optional: configure page setup (example: fit to one page)
                sheet.PageSetup.SetFitToPages(1, 1);
                // Set print area to all used cells (if needed)
                // sheet.PageSetup.PrintArea = sheet.Cells.MaxDisplayRange.Address; // Uncomment if required

                // Set image rendering options for PNG
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 96,
                    VerticalResolution = 96,
                    Transparent = false
                };

                // Create the renderer
                SheetRender renderer = new SheetRender(sheet, options);

                // Render each page (most simple sheets have a single page)
                for (int pageIndex = 0; pageIndex < renderer.PageCount; pageIndex++)
                {
                    // Build timestamped filename
                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmssfff");
                    string fileName = $"Sheet{sheet.Index + 1}_Page{pageIndex + 1}_{timestamp}.png";
                    string fullPath = Path.Combine(outputDir, fileName);

                    // Render the page to the file
                    renderer.ToImage(pageIndex, fullPath);

                    Console.WriteLine($"Page {pageIndex + 1} saved as \"{fullPath}\"");
                }

                Console.WriteLine("PNG export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}