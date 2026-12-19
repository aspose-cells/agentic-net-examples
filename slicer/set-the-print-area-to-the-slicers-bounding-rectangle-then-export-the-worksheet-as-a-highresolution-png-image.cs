// Title: Set worksheet print area from a slicer's bounding rectangle and export as a 300 DPI PNG with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set worksheet print area based on slicer position | export Excel worksheet to 300 DPI PNG using Aspose.Cells | retrieve slicer shape coordinates to define print range in Aspose.Cells | render worksheet print area to PNG with SheetRender in .NET | configure ImageOrPrintOptions for high‑resolution PNG export in C#
// Tags: slicer shape bounding rectangle print area | ImageOrPrintOptions high resolution PNG | SheetRender ToImage PNG export | Aspose.Cells define print area from slicer | 300 DPI worksheet image generation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Slicers;
using Aspose.Cells.Drawing;   // for Shape class

namespace AsposeCellsPrintAreaFromSlicer
{
    // The example loads an Excel workbook, obtains the first slicer's underlying Shape to read its UpperLeftRow/Column and LowerRightRow/Column, converts those indices to an A1 range, assigns that range to the worksheet's PageSetup.PrintArea, configures ImageOrPrintOptions for PNG with 300 DPI resolution and OnePagePerSheet, and uses SheetRender to render the defined print area to a single high‑resolution PNG file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "worksheet_high_res.png";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputFile}\": {ex.Message}");
                return;
            }

            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Determine the slicer's bounding rectangle.
            // ------------------------------------------------------------
            if (sheet.Slicers.Count == 0)
            {
                Console.WriteLine("No slicer found on the worksheet.");
                return;
            }

            // Get the first slicer
            Slicer slicer = sheet.Slicers[0];

            // The slicer itself does not expose position properties.
            // Retrieve the underlying shape by the slicer's name.
            Shape slicerShape = sheet.Shapes[slicer.Name];

            int startRow = slicerShape.UpperLeftRow;
            int startColumn = slicerShape.UpperLeftColumn;
            int endRow = slicerShape.LowerRightRow;
            int endColumn = slicerShape.LowerRightColumn;

            // Convert cell indices to A1 style addresses
            string topLeft = CellsHelper.CellIndexToName(startRow, startColumn);
            string bottomRight = CellsHelper.CellIndexToName(endRow, endColumn);
            string printArea = $"{topLeft}:{bottomRight}";

            Console.WriteLine($"Slicer bounding rectangle resolved to range: {printArea}");

            // ------------------------------------------------------------
            // 2. Set the worksheet's print area to the slicer's range.
            // ------------------------------------------------------------
            sheet.PageSetup.PrintArea = printArea;

            // ------------------------------------------------------------
            // 3. Configure high‑resolution image export options.
            // ------------------------------------------------------------
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,          // Export as PNG
                HorizontalResolution = 300,         // 300 DPI horizontal
                VerticalResolution = 300,           // 300 DPI vertical
                OnePagePerSheet = true              // Fit the whole area onto one image
            };

            // ------------------------------------------------------------
            // 4. Render the worksheet to a PNG image.
            // ------------------------------------------------------------
            try
            {
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                // With OnePagePerSheet set, there will be only one page (index 0)
                renderer.ToImage(0, outputFile);
                Console.WriteLine($"Worksheet exported successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to render worksheet to image: {ex.Message}");
            }
        }
    }
}
