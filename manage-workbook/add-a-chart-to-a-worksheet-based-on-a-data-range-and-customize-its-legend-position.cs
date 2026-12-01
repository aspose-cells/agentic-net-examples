// Title: Add a column chart from a data range and set the legend to the right using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create column chart from range A1:B5 with right‑hand legend | set legend position to right in Aspose.Cells chart programmatically | customize chart legend font Calibri bold using Aspose.Cells .NET | add chart to worksheet and include headers in data range with Aspose.Cells | Aspose.Cells example for positioning and styling chart legend
// Tags: column chart creation Aspose.Cells | legend position right Aspose.Cells | chart data range A1:B5 Aspose.Cells | legend font customization Aspose.Cells | add chart to worksheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartExample
{
    // This C# example creates a new workbook, populates cells A1:B5 with category and value data, adds a column chart, sets the chart data range (including headers), enables the legend, positions it on the right, customizes the legend font to bold Calibri 11, adds a chart title, and saves the file as ChartWithCustomLegend.xlsx.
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
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["A5"].PutValue("D");

                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(55);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(70);

                // Add a column chart to the worksheet
                // Parameters: ChartType, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                // The second argument indicates that the first column contains category (X) data
                chart.SetChartDataRange("A1:B5", true);

                // Enable the legend and set its position
                chart.ShowLegend = true;
                // Possible values: Top, Bottom, Left, Right, Corner, Custom, etc.
                chart.Legend.Position = LegendPositionType.Right;

                // Optional: customize legend appearance
                chart.Legend.Font.Name = "Calibri";
                chart.Legend.Font.Size = 11;
                chart.Legend.Font.IsBold = true;

                // Set a chart title
                chart.Title.Text = "Sample Column Chart";

                // Save the workbook to a file
                string outputPath = "ChartWithCustomLegend.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Chart created and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
