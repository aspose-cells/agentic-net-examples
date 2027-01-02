using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgEmbed
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output paths
            string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "Output");
            string svgPath = Path.Combine(outputFolder, "Worksheet.svg");
            string htmlPath = Path.Combine(outputFolder, "Worksheet.html");

            try
            {
                // Ensure output directory exists
                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                }

                // 1. Create a workbook and populate it with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample header
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("Total");

                // Sample rows
                string[] products = { "Apple", "Banana", "Orange", "Grapes" };
                double[] quantities = { 10, 5, 8, 12 };
                double[] prices = { 0.5, 0.3, 0.6, 1.2 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(quantities[i]);
                    cells[$"C{row}"].PutValue(prices[i]);
                    cells[$"D{row}"].Formula = $"=B{row}*C{row}";
                }

                // Footer formula for total sum
                int footerRow = products.Length + 3;
                cells[$"C{footerRow}"].PutValue("Grand Total:");
                cells[$"D{footerRow}"].Formula = $"=SUM(D2:D{footerRow - 1})";

                // Calculate formulas so that the SVG contains evaluated values
                workbook.CalculateFormula();

                // 2. Set up rendering options for SVG
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true, // Render the whole sheet on a single page
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // 3. Render the worksheet to an SVG file
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                // Page index is zero‑based; we have only one page because of OnePagePerSheet = true
                sheetRender.ToImage(0, svgPath);
                Console.WriteLine($"SVG file generated at: {svgPath}");

                // 4. Create an HTML document that embeds the SVG using the <object> tag
                string htmlContent = $@"<!DOCTYPE html>
<html lang=""en"">
<head>
    <meta charset=""UTF-8"">
    <title>Embedded SVG Worksheet</title>
    <style>
        body {{ font-family: Arial, Helvetica, sans-serif; margin: 20px; }}
        .svg-container {{ border: 1px solid #ccc; width: 100%; max-width: 800px; }}
    </style>
</head>
<body>
    <h1>Worksheet Rendered as SVG</h1>
    <div class=""svg-container"">
        <object data=""{Path.GetFileName(svgPath)}"" type=""image/svg+xml"" width=""100%"" height=""600"">
            Your browser does not support SVG rendering.
        </object>
    </div>
</body>
</html>";

                // Write the HTML file to the same output folder
                File.WriteAllText(htmlPath, htmlContent);
                Console.WriteLine($"HTML file generated at: {htmlPath}");

                // Optional: Inform the user how to view the result
                Console.WriteLine("Open the HTML file in a web browser to see the embedded SVG worksheet.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}