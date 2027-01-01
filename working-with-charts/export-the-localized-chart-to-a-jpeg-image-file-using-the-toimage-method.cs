using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;      // Required for FillPattern and ImageType enums
using Aspose.Cells.Rendering;

namespace ExportLocalizedChartToJpeg
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and set a specific culture (e.g., French)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                workbook.Settings.CultureInfo = new CultureInfo("fr-FR"); // localized settings

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used by the chart
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Header row
                sheet.Cells["A1"].PutValue("Produit");   // "Product" in French
                sheet.Cells["B1"].PutValue("Ventes");   // "Sales" in French

                // Data rows
                sheet.Cells["A2"].PutValue("Pomme");
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["A4"].PutValue("Banane");

                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(800);
                sheet.Cells["B4"].PutValue(1500);

                // -----------------------------------------------------------------
                // 3. Add a column chart that uses the data range
                // -----------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Ventes par produit"; // Localized title
                chart.SetChartDataRange("A1:B4", true);   // Include headers

                // Optional: format the series (e.g., solid fill)
                if (chart.NSeries.Count > 0)
                {
                    Series series = chart.NSeries[0];
                    // Ensure the fill type is pattern before setting the pattern
                    series.Area.FillFormat.FillType = FillType.Pattern;
                    series.Area.FillFormat.Pattern = FillPattern.Solid;
                    // Example of setting a specific color (uncomment if needed)
                    // series.Area.FillFormat.Color = Color.CornflowerBlue;
                }

                // -----------------------------------------------------------------
                // 4. Prepare image options for JPEG output
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Quality = 90 // JPEG quality (0-100)
                };

                // -----------------------------------------------------------------
                // 5. Export the chart to a JPEG file using ToImage
                // -----------------------------------------------------------------
                string outputImagePath = Path.Combine(Environment.CurrentDirectory, "LocalizedChart.jpg");
                try
                {
                    chart.ToImage(outputImagePath, imgOptions);
                    Console.WriteLine($"Chart successfully exported to JPEG: {outputImagePath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to export chart image: {ex.Message}");
                }

                // -----------------------------------------------------------------
                // 6. (Optional) Save the workbook for reference
                // -----------------------------------------------------------------
                string workbookPath = Path.Combine(Environment.CurrentDirectory, "WorkbookWithChart.xlsx");
                try
                {
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Workbook saved: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}