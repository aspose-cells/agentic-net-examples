// Title: Hide a specific data series in an Aspose.Cells column chart using C#
// Common Searches: C# Aspose.Cells hide a data series in a column chart | How to filter out a series from an Aspose.Cells chart programmatically | Toggle visibility of a chart series using the IsFiltered property in Aspose.Cells | Aspose.Cells example for removing second series from a column chart | Retrieve count of filtered series in an Aspose.Cells chart with .NET
// Tags: Aspose.Cells chart series visibility | C# IsFiltered property for chart series | Aspose.Cells column chart hide series | FilteredNSeries collection Aspose.Cells | programmatic chart series filtering .NET | toggle chart series visibility Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, adds sample data and a column chart with two series, then hides the second series by setting its IsFiltered property to true, outputs the number of hidden series via the FilteredNSeries collection, and saves the file as ToggleSeriesVisibility.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate sample data for two series
        worksheet.Cells["A1"].PutValue("Category");
        worksheet.Cells["B1"].PutValue("Series 1");
        worksheet.Cells["C1"].PutValue("Series 2");

        worksheet.Cells["A2"].PutValue("Q1");
        worksheet.Cells["A3"].PutValue("Q2");
        worksheet.Cells["A4"].PutValue("Q3");

        worksheet.Cells["B2"].PutValue(10);
        worksheet.Cells["B3"].PutValue(20);
        worksheet.Cells["B4"].PutValue(30);

        worksheet.Cells["C2"].PutValue(15);
        worksheet.Cells["C3"].PutValue(25);
        worksheet.Cells["C4"].PutValue(35);

        // Add a column chart to the worksheet
        int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
        Chart chart = worksheet.Charts[chartIndex];

        // Add two data series to the chart
        // First series uses B2:B4, second series uses C2:C4
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.Add("C2:C4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Hide the second series (index 1) by marking it as filtered
        chart.NSeries[1].IsFiltered = true;

        // Optional: output the number of filtered (hidden) series
        Console.WriteLine("Filtered series count: " + chart.FilteredNSeries.Count);

        // Save the workbook to a file
        workbook.Save("ToggleSeriesVisibility.xlsx");
    }
}
