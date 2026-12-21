// Title: Apply a corporate monochrome theme to a Waterfall chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply monochromatic palette to waterfall chart | set custom color theme for Excel waterfall chart programmatically with Aspose | change series colors of a waterfall chart to match branding using Aspose.Cells .NET | apply predefined chart theme to Waterfall chart in Aspose.Cells example | create waterfall chart with corporate color scheme using Aspose.Cells for .NET
// Tags: waterfall chart monochromatic palette Aspose.Cells | apply corporate color theme Excel chart .NET | Aspose.Cells chart series color customization | set chart theme programmatically C# | Aspose.Cells waterfall chart styling

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace WaterfallChartThemeDemo
{
    // The example creates a new workbook, populates it with sample category and value data, adds a Waterfall chart, sets a title, applies the fifth monochromatic color palette to the series to comply with corporate branding guidelines, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Output file path – adjust if necessary
            string outputFilePath = "WaterfallChartWithTheme.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and populate sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                // Sample categories and values for a waterfall chart
                string[] categories = { "Start", "Increase", "Decrease", "Increase", "End" };
                double[] values = { 5000, 1500, -800, 1200, 0 }; // The last value will be calculated by the chart

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A
                    cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // -------------------------------------------------
                // 2. Add a Waterfall chart
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 7, 0, 25, 12);
                Chart chart = sheet.Charts[chartIndex];

                // Set data range for the series
                chart.NSeries.Add("B2:B6", true);          // Values
                chart.NSeries.CategoryData = "A2:A6";      // Categories

                // Basic chart formatting
                chart.Title.Text = "Corporate Waterfall Chart";
                chart.Title.Font.Size = 14;
                chart.Title.Font.IsBold = true;

                // Ensure the chart uses the correct type (Waterfall)
                chart.Type = ChartType.Waterfall;

                // -------------------------------------------------
                // 3. Fine‑tune series colors using a monochrome palette
                // -------------------------------------------------
                // Some corporate guidelines require a specific palette for series.
                // Here we use the 5th monochromatic palette as an example.
                chart.NSeries.ChangeColors(ChartColorPaletteType.MonochromaticPalette5);

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
