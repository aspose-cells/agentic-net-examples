// Title: Create a single HTML file with embedded Base64 images from an Aspose.Cells workbook in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with images embedded as Base64 | How to generate a self‑contained HTML file from Excel using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 example | Save Excel chart as inline Base64 image in HTML with Aspose.Cells C# | Single‑file HTML export from Aspose.Cells without external CSS or images
// Tags: Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 | single-file HTML export Aspose.Cells | embed chart image as Base64 C# | inline images in HTML Aspose.Cells | export worksheet CSS inline Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for Chart and ChartType

// The sample creates a workbook, adds sample data and a column chart, then uses HtmlSaveOptions with ExportImagesAsBase64 enabled, ExportWorksheetCSSSeparately disabled, and ExportActiveWorksheetOnly set to true to save a single HTML file where all images, including the chart, are embedded as Base64 strings.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate it with sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            cells["A1"].PutValue("Month");
            cells["B1"].PutValue("Sales");
            cells["A2"].PutValue("Jan");
            cells["B2"].PutValue(1200);
            cells["A3"].PutValue("Feb");
            cells["B3"].PutValue(1500);
            cells["A4"].PutValue("Mar");
            cells["B4"].PutValue(1800);

            // -----------------------------------------------------------------
            // 2. Add a chart – the chart will be rendered as an image in HTML.
            // -----------------------------------------------------------------
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];
            chart.SetChartDataRange("A1:B4", true);
            chart.Title.Text = "Monthly Sales";

            // -----------------------------------------------------------------
            // 3. Configure HTML save options to embed all images as Base64.
            //    ExportWorksheetCSSSeparately = false ensures a single HTML file.
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportImagesAsBase64 = true,               // Embed images as Base64
                ExportWorksheetCSSSeparately = false,      // All CSS in the same file
                ExportActiveWorksheetOnly = true,          // Only the first sheet
                IsFullPathLink = false                     // Use relative links
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as a single HTML file.
            // -----------------------------------------------------------------
            string outputFile = Path.Combine(Directory.GetCurrentDirectory(), "WorkbookWithEmbeddedImages.html");
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"HTML file successfully created at: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during the export process:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
