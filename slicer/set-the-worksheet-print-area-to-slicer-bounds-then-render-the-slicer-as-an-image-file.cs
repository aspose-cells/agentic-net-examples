// Title: Set a worksheet print area that includes a slicer and export the slicer as a PNG image using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set print area to include slicer bounds | Export Excel slicer to PNG with Aspose.Cells .NET | Render worksheet containing a slicer to high‑resolution image using Aspose.Cells | C# code to save a slicer as a PNG file with Aspose.Cells | Define PageSetup.PrintArea for slicer and generate PNG in Aspose.Cells
// Tags: print area slicer Aspose.Cells | slicer PNG export Aspose.Cells | sheet render to PNG C# | Aspose.Cells slicer rendering | PageSetup.PrintArea slicer bounds

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Slicers;
using Aspose.Cells.Tables;

namespace SlicerPrintAreaToImage
{
    // The example creates a workbook, adds sample data and a table, inserts a slicer for the first column, sets the worksheet's print area to a range that encloses the slicer, and then renders the worksheet to a 300 dpi PNG image named SlicerImage.png using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output image
                const string outputImagePath = "SlicerImage.png";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data and create a table (ListObject)
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["A5"].PutValue("A");
                sheet.Cells["B5"].PutValue(40);
                sheet.Cells["A6"].PutValue("B");
                sheet.Cells["B6"].PutValue(50);

                // Add a table that covers the data range
                int tableIndex = sheet.ListObjects.Add(0, 0, 5, 1, true);
                ListObject table = sheet.ListObjects[tableIndex];
                // The Name property may not be available in all versions; omit if unsupported.

                // ------------------------------------------------------------
                // 2. Add a slicer for the first column of the table
                // ------------------------------------------------------------
                // The Add method may return the slicer index in some versions.
                int slicerIndex = sheet.Slicers.Add(table, table.ListColumns[0], 1, 3);
                Slicer slicer = sheet.Slicers[slicerIndex];
                slicer.Name = "CategorySlicer";

                // ------------------------------------------------------------
                // 3. Define the print area that includes the slicer
                // ------------------------------------------------------------
                // Since the exact slicer bounds are not exposed, use a range that safely contains it.
                string printArea = "C2:F10";
                Console.WriteLine($"Setting print area to: {printArea}");
                sheet.PageSetup.PrintArea = printArea;

                // ------------------------------------------------------------
                // 4. Render the worksheet (containing only the slicer) to an image
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputImagePath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Render the first (and only) page of the worksheet
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                renderer.ToImage(0, outputImagePath);

                Console.WriteLine($"Slicer image saved to: {outputImagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
