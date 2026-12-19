// Title: Export the first worksheet of an Excel workbook to a PNG file with default DPI using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export first worksheet to PNG with default resolution | How to generate a quick preview PNG of the first sheet in an Excel file using Aspose.Cells | Aspose.Cells SheetRender ToImage example for first page PNG in .NET | Render Excel worksheet to PNG without specifying DPI in C# | Create a PNG preview of an Excel workbook's first sheet using Aspose.Cells API
// Tags: SheetRender first worksheet PNG | ImageOrPrintOptions default DPI | Aspose.Cells export worksheet to PNG | C# generate Excel sheet preview image | Aspose.Cells quick preview PNG

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsWorksheetToPng
{
    // The sample loads an Excel workbook, checks for at least one worksheet, and uses Aspose.Cells' ImageOrPrintOptions (PNG type, default 96 DPI) together with SheetRender to render only the first page of the first worksheet to a PNG file. Resources are disposed after rendering and success or error messages are displayed.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PNG image
            string inputFile = "input.xlsx";
            string outputFile = "output.png";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputFile);

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Get the first worksheet (index 0)
                Worksheet firstSheet = workbook.Worksheets[0];

                // Create default image/print options.
                // No custom resolution is set – defaults (96 DPI) are used.
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png // Explicitly set PNG output type
                };

                // Initialize the SheetRender with the worksheet and options
                SheetRender sheetRender = new SheetRender(firstSheet, options);

                // Render the first page (page index 0) to a PNG file.
                // For quick preview we render only the first page.
                sheetRender.ToImage(0, outputFile);

                // Clean up resources
                sheetRender.Dispose();
                firstSheet.Dispose();
                workbook.Dispose();

                Console.WriteLine($"Successfully rendered the first worksheet to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during rendering:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
