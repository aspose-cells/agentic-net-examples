using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgDemo
{
    public class Program
    {
        [STAThread]
        public static void Main()
        {
            try
            {
                // Load or create a workbook
                Workbook workbook = LoadOrCreateWorkbook();

                // Render the first worksheet to SVG and save it to a file
                const string svgPath = "worksheet.svg";
                RenderWorksheetToSvgFile(workbook.Worksheets[0], svgPath);

                Console.WriteLine($"SVG file saved to: {Path.GetFullPath(svgPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Loads an existing workbook from "sample.xlsx" if it exists; otherwise creates a new workbook with sample data.
        /// </summary>
        private static Workbook LoadOrCreateWorkbook()
        {
            const string samplePath = "sample.xlsx";

            if (File.Exists(samplePath))
            {
                // Load existing workbook
                return new Workbook(samplePath);
            }

            // Create a new workbook with sample data
            var wb = new Workbook();
            var sheet = wb.Worksheets[0];
            sheet.Name = "Demo";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["C1"].PutValue("Price");

            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["C2"].PutValue(0.5);

            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(7);
            sheet.Cells["C3"].PutValue(0.3);

            sheet.Cells["A4"].PutValue("Total");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
            sheet.Cells["C4"].Formula = "=SUM(C2:C3)";

            // Save the sample file for future runs (optional)
            wb.Save(samplePath, SaveFormat.Xlsx);
            return wb;
        }

        /// <summary>
        /// Renders the specified worksheet to an SVG file.
        /// </summary>
        /// <param name="worksheet">Worksheet to render.</param>
        /// <param name="outputPath">Path of the SVG file to create.</param>
        private static void RenderWorksheetToSvgFile(Worksheet worksheet, string outputPath)
        {
            // Configure rendering options for SVG
            var options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                OnePagePerSheet = true
            };

            SheetRender sheetRender = null;
            try
            {
                sheetRender = new SheetRender(worksheet, options);
                using (var svgStream = new MemoryStream())
                {
                    // Render the first page to the stream
                    sheetRender.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    // Write the SVG content to the output file
                    using (var fileStream = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                    {
                        svgStream.CopyTo(fileStream);
                    }
                }
            }
            finally
            {
                // Ensure resources are released
                sheetRender?.Dispose();
            }
        }
    }
}