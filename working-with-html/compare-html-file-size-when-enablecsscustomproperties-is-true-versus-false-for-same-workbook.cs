// Title: Comparing HTML file size when saving a workbook with EnableCssCustomProperties true vs false in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# compare HTML size with EnableCssCustomProperties true and false | measure difference in generated HTML file size using HtmlSaveOptions.EnableCssCustomProperties .NET | how to determine if EnableCssCustomProperties increases HTML output size in Aspose.Cells | C# Aspose.Cells save workbook to HTML with and without CSS custom properties and get file size | impact of HtmlSaveOptions.EnableCssCustomProperties on HTML file size Aspose.Cells
// Tags: HtmlSaveOptions.EnableCssCustomProperties | Aspose.Cells HTML size analysis | C# workbook to HTML with CSS custom properties | Base64 image embedding Aspose.Cells HTML | Export grid lines Aspose.Cells HTML

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// The example creates a sample workbook, applies styling, and saves it twice to HTML—once with HtmlSaveOptions.EnableCssCustomProperties set to true and once set to false (both with images embedded as Base64 and grid lines exported). It then reads the file sizes of the two HTML outputs and reports which version is larger or if they are equal.
class Program
{
    static void Main()
    {
        // Paths for the generated HTML files
        const string htmlWithCustomProps = "Workbook_EnableCssCustomProperties_True.html";
        const string htmlWithoutCustomProps = "Workbook_EnableCssCustomProperties_False.html";

        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with some data and formatting.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate data
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["C1"].PutValue("Quantity");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.25);
            cells["C2"].PutValue(120);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(0.80);
            cells["C3"].PutValue(200);
            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(2.50);
            cells["C4"].PutValue(75);

            // Apply header style
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            headerStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

            StyleFlag flag = new StyleFlag { All = true };
            cells.CreateRange("A1:C1").ApplyStyle(headerStyle, flag);

            // -----------------------------------------------------------------
            // 2. Save HTML with EnableCssCustomProperties = true
            // -----------------------------------------------------------------
            HtmlSaveOptions optionsTrue = new HtmlSaveOptions
            {
                EnableCssCustomProperties = true,
                ExportImagesAsBase64 = true, // embed images to keep comparison simple
                ExportGridLines = true
            };
            workbook.Save(htmlWithCustomProps, optionsTrue);
            Console.WriteLine($"Saved HTML with EnableCssCustomProperties = true to '{htmlWithCustomProps}'.");

            // -----------------------------------------------------------------
            // 3. Save HTML with EnableCssCustomProperties = false
            // -----------------------------------------------------------------
            HtmlSaveOptions optionsFalse = new HtmlSaveOptions
            {
                EnableCssCustomProperties = false,
                ExportImagesAsBase64 = true,
                ExportGridLines = true
            };
            workbook.Save(htmlWithoutCustomProps, optionsFalse);
            Console.WriteLine($"Saved HTML with EnableCssCustomProperties = false to '{htmlWithoutCustomProps}'.");

            // -----------------------------------------------------------------
            // 4. Compare file sizes (ensure files exist before accessing)
            // -----------------------------------------------------------------
            long sizeTrue = File.Exists(htmlWithCustomProps) ? new FileInfo(htmlWithCustomProps).Length : 0;
            long sizeFalse = File.Exists(htmlWithoutCustomProps) ? new FileInfo(htmlWithoutCustomProps).Length : 0;

            Console.WriteLine();
            Console.WriteLine("=== HTML File Size Comparison ===");
            Console.WriteLine($"Size with EnableCssCustomProperties = true : {sizeTrue} bytes");
            Console.WriteLine($"Size with EnableCssCustomProperties = false: {sizeFalse} bytes");

            if (sizeTrue > sizeFalse)
            {
                Console.WriteLine($"The file with custom properties is larger by {sizeTrue - sizeFalse} bytes.");
            }
            else if (sizeFalse > sizeTrue)
            {
                Console.WriteLine($"The file without custom properties is larger by {sizeFalse - sizeTrue} bytes.");
            }
            else
            {
                Console.WriteLine("Both files have the same size.");
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during processing:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
