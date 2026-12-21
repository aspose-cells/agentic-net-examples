// Title: Render an Excel worksheet to a JPEG image with hidden gridlines using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide worksheet gridlines when saving as JPEG | Convert Excel sheet to JPEG without gridlines using Aspose.Cells | C# export workbook page to JPEG image with gridlines disabled | ImageOrPrintOptions settings for JPEG output with no gridlines in Aspose.Cells | SheetRender ToImage example for JPEG export with hidden gridlines
// Tags: worksheet to jpeg rendering Aspose.Cells | disable gridlines in Excel image export | ImageOrPrintOptions JPEG configuration C# | SheetRender ToImage method usage | Aspose.Cells hide gridlines during rendering

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // Needed for ImageType enum
using Aspose.Cells.Rendering;

namespace WorksheetToJpegExample
{
    // This example creates a workbook, fills it with data, turns off gridlines via IsGridlinesVisible = false, configures ImageOrPrintOptions for JPEG output, and uses SheetRender to generate a JPEG file of the worksheet.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates an empty workbook (default format Xlsx)
                Worksheet sheet = workbook.Worksheets[0]; // get the first worksheet

                // Add some data so the rendered image is meaningful
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                sheet.Cells["C4"].Formula = "=SUM(C2:C3)";

                // Calculate formulas so that the total values are stored
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Hide gridlines on the worksheet.
                // -----------------------------------------------------------------
                sheet.IsGridlinesVisible = false;

                // -----------------------------------------------------------------
                // 3. Set up image rendering options for JPEG output.
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,          // Output format
                    HorizontalResolution = 150,          // DPI settings (optional)
                    VerticalResolution = 150,
                    OnePagePerSheet = true               // Render the whole sheet as one image
                };

                // -----------------------------------------------------------------
                // 4. Render the worksheet to a JPEG file.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "WorksheetOutput.jpg");

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                SheetRender sheetRender = new SheetRender(sheet, imgOptions);
                // The first (and only) page index is 0
                sheetRender.ToImage(0, outputPath);

                Console.WriteLine($"Worksheet rendered successfully to JPEG file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while rendering the worksheet:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
