// Title: Hide the legend of an Excel column chart and confirm no legend entries using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells hide chart legend and ensure it is not rendered | How to remove legend entries from an Excel chart with Aspose.Cells .NET | Check if chart legend is deleted in Aspose.Cells C# example | Aspose.Cells chart legend IsDeleted property usage in C# | Programmatically hide Excel chart legend using Aspose.Cells API
// Tags: Aspose.Cells chart legend IsDeleted | hide Excel chart legend C# | verify legend entries count Aspose.Cells | column chart creation Aspose.Cells .NET | save workbook as XLSX Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideChartLegendDemo
{
    // The example creates a new workbook, adds sample data, builds a column chart, sets chart.Legend.IsDeleted to true to hide the legend, reads the IsDeleted flag and the LegendEntries count to confirm no entries are rendered, and saves the file as ChartWithHiddenLegend.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the generated workbook will be saved
            const string outputPath = "ChartWithHiddenLegend.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["A5"].PutValue("Q4");
                sheet.Cells["B5"].PutValue(200);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // 4. Hide the chart legend
                // The Legend object has an IsDeleted property that removes it from rendering
                chart.Legend.IsDeleted = true;

                // 5. Verify that the legend is hidden
                bool legendDeleted = chart.Legend.IsDeleted;
                int legendEntryCount = chart.Legend.LegendEntries.Count;

                Console.WriteLine("Legend.IsDeleted = " + legendDeleted);
                Console.WriteLine("Number of legend entries (should be 0 or not rendered) = " + legendEntryCount);

                // Additionally, check each legend entry's IsDeleted flag (they are automatically ignored)
                for (int i = 0; i < legendEntryCount; i++)
                {
                    LegendEntry entry = chart.Legend.LegendEntries[i];
                    Console.WriteLine($"LegendEntry[{i}].IsDeleted = {entry.IsDeleted}");
                }

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Open the file to confirm that the chart has no visible legend.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
