// Title: Insert an exponential trendline into the first series of a column chart using Aspose.Cells for .NET (C#)
// Common Searches: how to add an exponential trendline to a column chart series using Aspose.Cells C# | Aspose.Cells C# set trendline type to exponential for the first data series | display trendline equation and R-squared value in an Aspose.Cells chart | programmatically add a regression line to a chart series with Aspose.Cells .NET | create a column chart with exponential trendline and save as XLSX using Aspose.Cells
// Tags: add exponential trendline Aspose.Cells C# | chart series trendline type Aspose.Cells | display trendline equation Aspose.Cells | column chart regression line Aspose.Cells | save workbook with trendline Aspose.Cells Xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineExample
{
    // The example creates a new workbook, fills it with sample sales data, adds a column chart, inserts an exponential trendline into the first data series, sets a custom name, enables equation and R-squared display, and saves the result as an XLSX file using Aspose.Cells for .NET.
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
                // Category labels
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");

                // Corresponding values
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(210);
                sheet.Cells["B6"].PutValue(240);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // Values series
                chart.NSeries.Add("B2:B6", true);
                // Category (X) axis labels
                chart.NSeries.CategoryData = "A2:A6";

                // Insert an exponential trendline into the first data series
                // Add the trendline and capture its index
                int trendlineIndex = chart.NSeries[0].TrendLines.Add(TrendlineType.Exponential);
                Trendline trendline = chart.NSeries[0].TrendLines[trendlineIndex];

                // Optional: set a custom name and display equation/R² on the chart
                trendline.Name = "Exponential Trend";
                trendline.DisplayEquation = true;
                trendline.DisplayRSquared = true;

                // Save the workbook to a file
                string outputPath = "TrendlineExponential.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
