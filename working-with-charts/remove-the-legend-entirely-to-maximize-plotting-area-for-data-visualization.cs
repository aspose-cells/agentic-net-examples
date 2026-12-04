// Title: Remove the legend from an Aspose.Cells column chart in C# to maximize the plot area
// Common Searches: C# Aspose.Cells hide chart legend to increase plot area | How to disable legend in a column chart using Aspose.Cells .NET | Aspose.Cells ShowLegend false example for Excel chart | Programmatically remove legend from Excel chart with Aspose.Cells C# | Increase chart plotting space by turning off legend in Aspose.Cells
// Tags: Aspose.Cells chart legend visibility C# | Aspose.Cells column chart plot area increase | Aspose.Cells ShowLegend false example | Aspose.Cells programmatic legend removal | Aspose.Cells Excel chart layout .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RemoveLegendDemo
{
    // The example creates a workbook, adds sample data, inserts a column chart, assigns the data range, disables the chart legend by setting ShowLegend to false, and saves the file as ChartWithoutLegend.xlsx, thereby maximizing the chart's plotting area.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 12);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Remove the legend completely to maximize plotting area
                chart.ShowLegend = false;

                // Save the workbook to a file
                string outputPath = "ChartWithoutLegend.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Legend has been removed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart without a legend:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
