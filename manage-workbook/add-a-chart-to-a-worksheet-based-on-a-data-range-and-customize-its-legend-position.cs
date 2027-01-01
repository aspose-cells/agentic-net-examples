// Title: Add a column chart with a right‑aligned legend to an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to create a column chart from a data range and set legend position with Aspose.Cells C# | Aspose.Cells C# example for adding chart legend on the right side | set chart legend location to right in an Excel file using Aspose.Cells .NET | define chart data range A1:B5 and customize legend with Aspose.Cells | C# code to generate column chart with right legend in .xlsx using Aspose.Cells
// Tags: add column chart Aspose.Cells .NET | configure chart legend location Aspose.Cells | specify chart data range A1:B5 Aspose.Cells | generate chart with legend Aspose.Cells C# | export workbook to xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendExample
{
    // The example creates a new workbook, fills cells A1:B5 with category and value data, adds a column chart based on that range, enables the legend and positions it on the right, sets a chart title, and saves the file as ChartWithLegend.xlsx.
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
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["A5"].PutValue("Delta");

                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(55);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(70);

                // Add a column chart to the worksheet
                // Parameters: ChartType, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Define the data range for the chart (including headers)
                // The first parameter is the range string, the second indicates that the first column contains category labels
                chart.SetChartDataRange("A1:B5", true);

                // Enable the legend and set its position
                chart.ShowLegend = true;
                // Possible positions: Top, Bottom, Left, Right, Corner, Custom
                chart.Legend.Position = LegendPositionType.Right;

                // Optional: give the chart a title
                chart.Title.Text = "Sample Column Chart";

                // Save the workbook to a file
                string outputPath = "ChartWithLegend.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
