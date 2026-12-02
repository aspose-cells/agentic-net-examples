// Title: Enable data labels to display point values for the first series of a column chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# show data label values for first series of column chart | display point values on column chart series using Aspose.Cells .NET | enable data labels for a specific series in an Aspose.Cells chart | C# Aspose.Cells add data labels to column chart series | how to turn on data labels for chart series in Aspose.Cells workbook
// Tags: Aspose.Cells column chart data labels | show numeric values on chart series .NET | first series data label activation Aspose.Cells | C# chart series labeling with Aspose.Cells | Aspose.Cells chart series customization

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, fills it with category and value data, adds a column chart, links the data range to the chart series, enables data labels to show numeric values for the first series, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 12);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);          // Y values
            chart.NSeries.CategoryData = "A2:A4";      // X (category) values

            // Enable data labels for the first series to display point values
            Series firstSeries = chart.NSeries[0];
            firstSeries.DataLabels.ShowValue = true;   // Show the numeric value for each point

            // Optional: also show category names on the data labels
            // firstSeries.DataLabels.ShowCategoryName = true;

            // Save the workbook to a file
            string outputPath = "ChartWithDataLabels.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
