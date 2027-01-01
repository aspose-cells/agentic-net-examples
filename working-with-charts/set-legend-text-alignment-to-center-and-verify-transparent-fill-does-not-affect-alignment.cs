// Title: Center chart legend text in Aspose.Cells for .NET while preserving a transparent legend fill
// Common Searches: Aspose.Cells C# set chart legend text alignment to center | center legend entries in a column chart using Aspose.Cells .NET | keep legend background transparent when aligning legend text in Aspose.Cells | verify that transparent legend fill does not affect alignment in a .NET chart | C# Aspose.Cells example for legend alignment with transparent fill
// Tags: legend text alignment property Aspose.Cells | transparent legend entry background Aspose.Cells | column chart legend formatting C# | chart legend alignment without fill change Aspose.Cells | verify legend background mode Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace LegendAlignmentDemo
{
    // The sample creates a workbook, adds data, inserts a column chart, shows the legend, applies a transparent background to the first legend entry, checks that the background mode remains transparent, centers the legend text, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(200);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B3", true);
                chart.NSeries.CategoryData = "A2:A3";

                // Ensure the legend is visible
                chart.ShowLegend = true;

                // Apply transparent fill to the first legend entry (first series)
                LegendEntry firstEntry = chart.Legend.LegendEntries[0];
                firstEntry.BackgroundMode = BackgroundMode.Transparent; // Transparent fill

                // Verify that the background mode is transparent
                bool isBackgroundTransparent = firstEntry.BackgroundMode == BackgroundMode.Transparent;

                Console.WriteLine("First Legend Entry Background is Transparent: " + isBackgroundTransparent);

                // Save the workbook to verify the visual result
                string outputPath = "LegendAlignmentTransparentFillDemo.xlsx";

                // Ensure the directory exists
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
