// Title: Add a custom percentage formatter to pie chart data labels with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to display pie chart data labels as percentages using NumberFormat | C# set custom label formatter for pie chart values in Aspose.Cells | Add % sign to pie chart labels with Aspose.Cells .NET example | Configure data label number format for a pie chart in Aspose.Cells workbook | Save a workbook containing a pie chart with custom data labels using OoxmlSaveOptions
// Tags: pie chart data label numberformat Aspose.Cells | percentage label formatting C# Aspose.Cells | configure data label value display Aspose.Cells chart | generate pie chart from fractional values Aspose.Cells | save workbook using OoxmlSaveOptions Aspose.Cells | disable built‑in percentage display Aspose.Cells data labels

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsPieChartCustomLabel
{
    // The example creates a new workbook, fills it with category names and fractional values, adds a pie chart, and customizes the chart's data labels to show the raw values formatted as percentages by setting NumberFormat to "0%" while turning off the default percentage display. The workbook is then saved with OoxmlSaveOptions that automatically create the output directory.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the resulting workbook will be saved
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "output");
                string outputPath = Path.Combine(outputDir, "PieChartWithCustomLabels.xlsx");

                // Ensure the output directory exists
                if (!Directory.Exists(outputDir))
                    Directory.CreateDirectory(outputDir);

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pie chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["A5"].PutValue("Delta");

                // Values expressed as fractions (e.g., 0.25 = 25%)
                sheet.Cells["B2"].PutValue(0.25);
                sheet.Cells["B3"].PutValue(0.35);
                sheet.Cells["B4"].PutValue(0.20);
                sheet.Cells["B5"].PutValue(0.20);

                // Add a pie chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 15);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                pieChart.NSeries.Add("B2:B5", true);
                pieChart.NSeries.CategoryData = "A2:A5";

                // Configure data labels
                DataLabels dataLabels = pieChart.NSeries[0].DataLabels;
                dataLabels.ShowValue = true;
                dataLabels.NumberFormat = "0%"; // Append percentage sign
                dataLabels.ShowCategoryName = false;
                dataLabels.ShowSeriesName = false;
                dataLabels.ShowLegendKey = false;
                dataLabels.ShowPercentage = false; // Value already formatted as percentage

                // Re‑calculate the chart to apply formatting
                pieChart.Calculate();

                // Save the workbook using OoxmlSaveOptions (supports CreateDirectory)
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions
                {
                    CreateDirectory = true
                };
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
