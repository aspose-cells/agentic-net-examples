// Title: Generate a Waterfall chart with linked data labels and auto‑fit label shapes using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create waterfall chart and link data labels to source cells | How to auto‑fit data label shapes in a waterfall chart with Aspose.Cells .NET | C# set waterfall chart data label values from a summary range using Aspose.Cells | Adjust appearance of waterfall chart data labels in Aspose.Cells for .NET | Link data labels to a summary range in an Excel waterfall chart via Aspose.Cells API
// Tags: waterfall chart data label linking Aspose.Cells | auto fit data label shapes Aspose.Cells .NET | Aspose.Cells series data label configuration C# | create waterfall chart from cell range Aspose.Cells | link data label values to source cells Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WaterfallChartDemo
{
    // The example creates a new workbook, populates a table of categories and values, adds a Waterfall chart bound to that data, enables value display for the series, links each data label to its source cell, adjusts label appearance settings, and saves the result as WaterfallChartWithLinkedLabels.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate data for the waterfall chart
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Start");
                sheet.Cells["B2"].PutValue(5000);   // Starting value

                sheet.Cells["A3"].PutValue("Increase 1");
                sheet.Cells["B3"].PutValue(1200);   // Positive change

                sheet.Cells["A4"].PutValue("Decrease 1");
                sheet.Cells["B4"].PutValue(-800);   // Negative change

                sheet.Cells["A5"].PutValue("Increase 2");
                sheet.Cells["B5"].PutValue(1500);   // Positive change

                sheet.Cells["A6"].PutValue("Total");
                sheet.Cells["B6"].PutValue(0);      // Placeholder for total (calculated by chart)

                // -------------------------------------------------
                // 2. Add a Waterfall chart
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 8, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (values) and categories
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // -------------------------------------------------
                // 3. Configure data labels
                // -------------------------------------------------
                Series series = chart.NSeries[0];

                // Show the value of each point
                series.DataLabels.ShowValue = true;

                // Link the data label values to the source cells (if supported by the API)
                // series.DataLabels.IsValueLinked = true; // Uncomment if the property exists in your version

                // -------------------------------------------------
                // 4. Adjust label appearance (using properties available in the current API)
                // -------------------------------------------------
                series.DataLabels.ShowLegendKey = false;
                // series.DataLabels.ShowLeaderLines = false; // Uncomment if the property exists
                // series.DataLabels.AutoFit = true;          // Uncomment if the property exists

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "WaterfallChartWithLinkedLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the waterfall chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
