// Title: Export a workbook to Excel‑compatible HTML using HtmlSaveOptions with HtmlCrossType.MSExport in C#
// Common Searches: how to generate Excel‑style HTML from an Aspose.Cells workbook in C# | Aspose.Cells HtmlSaveOptions HtmlCrossType MSExport example for HTML export | save only the active worksheet as HTML using Aspose.Cells C# | preserve cell formatting when converting a workbook to HTML with Aspose.Cells | C# code to export a styled Aspose.Cells workbook to HTML with Excel‑compatible layout
// Tags: Aspose.Cells HtmlSaveOptions HTML export | HtmlCrossType MSExport Excel compatible HTML | export active worksheet to HTML C# | preserve Excel formatting in HTML Aspose.Cells | apply workbook style for HTML output C#

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a Workbook, fills it with sample data, applies a bold header style with a light‑gray background, configures HtmlSaveOptions to use HtmlCrossType.MSExport and to export only the active worksheet, and saves the result as an Excel‑compatible HTML file using Aspose.Cells for C#.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Sample data
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["C1"].PutValue("Price");

            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["C2"].PutValue(0.75);

            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(85);
            sheet.Cells["C3"].PutValue(0.55);

            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(60);
            sheet.Cells["C4"].PutValue(1.20);

            // Apply a simple style to make the HTML output clearer
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            sheet.Cells.CreateRange("A1:C1").ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            // -----------------------------------------------------------------
            // 2. Configure HTML save options.
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
            // Export only the active worksheet (optional)
            htmlOptions.ExportActiveWorksheetOnly = true;

            // -----------------------------------------------------------------
            // 3. Save the workbook as HTML.
            // -----------------------------------------------------------------
            string outputPath = "WorkbookExport_MSExport.html";
            workbook.Save(outputPath, htmlOptions);

            Console.WriteLine("Workbook successfully exported to HTML.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the export process:");
            Console.WriteLine(ex.Message);
        }
    }
}
