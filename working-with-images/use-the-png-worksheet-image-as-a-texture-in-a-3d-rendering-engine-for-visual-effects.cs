using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsTexture3D
{
    class Program
    {
        // Path to the Excel file and the rendered PNG image
        private const string ExcelFilePath = "SampleWorkbook.xlsx";
        private const string PngImagePath = "WorksheetTexture.png";

        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Ensure we have an Excel workbook to render.
                // ------------------------------------------------------------
                if (!File.Exists(ExcelFilePath))
                {
                    CreateSampleWorkbook(ExcelFilePath);
                    Console.WriteLine($"Created sample workbook at '{ExcelFilePath}'.");
                }

                // ------------------------------------------------------------
                // 2. Render the first worksheet page to a PNG image using Aspose.Cells.
                // ------------------------------------------------------------
                RenderWorksheetToPng(ExcelFilePath, PngImagePath);
                Console.WriteLine($"Worksheet rendered to PNG at '{PngImagePath}'.");

                // ------------------------------------------------------------
                // 3. At this point the PNG can be used as a texture in any 3D engine.
                // ------------------------------------------------------------
                Console.WriteLine("PNG texture is ready for use in a 3D rendering engine.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a minimal workbook with some data for demonstration purposes.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            var wb = new Workbook();
            var sheet = wb.Worksheets[0];

            // Populate a few cells
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(85);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(45);

            // Apply a simple style
            var style = wb.CreateStyle();
            style.Font.Name = "Arial";
            style.Font.Size = 12;
            style.Font.IsBold = true;
            sheet.Cells.CreateRange("A1:B1").ApplyStyle(style, new StyleFlag { FontBold = true, FontSize = true, FontName = true });

            // Save the workbook
            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Renders the first page of the first worksheet of the given workbook to a PNG file.
        /// </summary>
        private static void RenderWorksheetToPng(string workbookPath, string outputPngPath)
        {
            // Load workbook
            var workbook = new Workbook(workbookPath);
            var worksheet = workbook.Worksheets[0];

            // Configure image options for PNG output
            var imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true,
                HorizontalResolution = 300,
                VerticalResolution = 300,
                Transparent = false
            };

            // Create SheetRender and render the first page (index 0)
            var sheetRender = new SheetRender(worksheet, imgOptions);
            if (sheetRender.PageCount == 0)
                throw new InvalidOperationException("The worksheet produced no renderable pages.");

            sheetRender.ToImage(0, outputPngPath);
        }
    }
}