using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace GridlineRenderVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the output image
                const string outputImagePath = "OnlyBorders.png";

                // 1. Create a new workbook and get the first worksheet
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Book");
                sheet.Cells["B2"].PutValue(19.99);
                sheet.Cells["A3"].PutValue("Pen");
                sheet.Cells["B3"].PutValue(2.99);

                // 3. Apply thin borders to the used range so that only borders are visible
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;
                Style borderStyle = workbook.CreateStyle();
                borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
                usedRange.ApplyStyle(borderStyle, new StyleFlag { Borders = true });

                // 4. Hide the worksheet gridlines (these are the solid gridlines)
                // This ensures that only the explicit cell borders we added are rendered.
                sheet.IsGridlinesVisible = false;                 // On‑screen view
                sheet.PageSetup.PrintGridlines = false;           // Printing/rendering

                // 5. Configure rendering options
                var renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,    // ImageType is in Aspose.Cells.Drawing
                    GridlineType = GridlineType.Hair
                };

                // 6. Render the first (and only) sheet to an image
                var renderer = new SheetRender(sheet, renderOptions);
                renderer.ToImage(0, outputImagePath);

                // 7. Verify that the image file was created
                if (File.Exists(outputImagePath))
                {
                    Console.WriteLine($"Image successfully generated: {Path.GetFullPath(outputImagePath)}");
                    Console.WriteLine("Verification: Only cell borders should be visible; solid gridlines are disabled.");
                }
                else
                {
                    Console.WriteLine("Failed to generate the image file.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}