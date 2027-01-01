// Title: How to make chart legend entries transparent in an Excel file using Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set chart legend entry background to transparent | C# create Excel chart with transparent legend using Aspose.Cells | How to remove fill from legend entries in Aspose.Cells chart | Make legend background invisible in Aspose.Cells column chart C# | Set BackgroundMode.Transparent for legend entries with Aspose.Cells API
// Tags: transparent legend entries Aspose.Cells C# | BackgroundMode.Transparent chart legend | legend entry no fill Aspose.Cells | Excel chart legend transparency Aspose.Cells | Aspose.Cells chart legend formatting

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TransparentLegendDemo
{
    // The example creates a workbook, adds sample data, builds a column chart, enables the legend, and then sets each LegendEntry's BackgroundMode to Transparent and IsTextNoFill to true, producing legend items with no background fill before saving the file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Series 1");
                worksheet.Cells["C1"].PutValue("Series 2");

                worksheet.Cells["A2"].PutValue("Q1");
                worksheet.Cells["A3"].PutValue("Q2");
                worksheet.Cells["A4"].PutValue("Q3");

                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["B3"].PutValue(50);
                worksheet.Cells["B4"].PutValue(40);

                worksheet.Cells["C2"].PutValue(20);
                worksheet.Cells["C3"].PutValue(60);
                worksheet.Cells["C4"].PutValue(35);

                // Add a column chart
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:C4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Ensure the legend is displayed
                chart.ShowLegend = true;

                // Apply transparent background to all legend entries (method 1)
                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    LegendEntry entry = chart.NSeries[i].LegendEntry;
                    entry.BackgroundMode = BackgroundMode.Transparent; // Transparent fill
                    entry.IsTextNoFill = true;                         // No fill for the text itself
                }

                // Apply transparent background to any additional legend entries (method 2)
                if (chart.Legend != null && chart.Legend.LegendEntries != null)
                {
                    foreach (LegendEntry entry in chart.Legend.LegendEntries)
                    {
                        entry.BackgroundMode = BackgroundMode.Transparent;
                        entry.IsTextNoFill = true;
                    }
                }

                // Save the workbook
                string outputPath = "TransparentLegendDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
