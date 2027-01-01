// Title: Export a French‑localized column chart to a high‑resolution PNG file with Aspose.Cells ToImage in C#
// Common Searches: how to export a chart with French locale to PNG using Aspose.Cells C# | Aspose.Cells C# export column chart as 300 DPI PNG image | set workbook culture to fr-FR and save chart as image with ToImage method | configure ImageOrPrintOptions for high‑resolution PNG when exporting Aspose.Cells chart | save localized chart title to PNG file using Aspose.Cells ToImage in .NET
// Tags: Aspose.Cells ToImage PNG export | localized chart rendering Aspose.Cells | chart globalization settings fr-FR | high‑resolution image export options C# | column chart image generation Aspose.Cells | workbook culture configuration Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The example creates a workbook, fills it with month and sales data, adds a column chart, applies the French (fr-FR) culture to the workbook, sets a French title, configures ImageOrPrintOptions for PNG with 300 dpi resolution, and exports the chart to a high‑resolution PNG file using the chart.ToImage method.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // 2. Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["B1"].PutValue("Sales");
            string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
            double[] sales = { 1200, 1500, 1800, 1300, 1700 };
            for (int i = 0; i < months.Length; i++)
            {
                sheet.Cells[i + 1, 0].PutValue(months[i]);   // Column A
                sheet.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
            }

            // 3. Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // 4. Set the data source for the chart
            chart.NSeries.Add("B2:B6", true);
            chart.NSeries.CategoryData = "A2:A6";

            // 5. Localize the chart (example: French culture)
            //    Aspose.Cells applies culture settings via ChartGlobalizationSettings.
            //    If the property is unavailable, we can set the workbook's culture directly.
            workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

            // 6. Set a localized title for the chart
            chart.Title.Text = "Ventes Mensuelles"; // "Monthly Sales" in French
            chart.Title.Font.Color = System.Drawing.Color.DarkBlue;
            chart.Title.Font.Size = 14;

            // 7. Prepare image export options
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            // 8. Export the chart to a PNG file using the ToImage method
            string outputPath = "localized_chart.png";
            chart.ToImage(outputPath, imgOptions);

            Console.WriteLine($"Chart successfully exported to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while exporting the chart:");
            Console.WriteLine(ex.Message);
        }
    }
}
