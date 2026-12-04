// Title: Display percentage data labels on a pie chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set pie chart data labels to show percentages only | How to enable percentage labels on an Excel pie chart using Aspose.Cells .NET | C# example for displaying only percentages in chart data labels with Aspose.Cells | Show percentage values instead of raw numbers in Aspose.Cells pie chart | Configure ChartDataLabel.ShowPercentage property in Aspose.Cells code
// Tags: pie chart percentage labels Aspose.Cells | percentage label property Aspose.Cells .NET | hide raw values in chart data labels Aspose.Cells | create pie chart with NSeries Aspose.Cells | save Excel workbook with percentage labels Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, adds category and value data, inserts a pie chart, and configures its first series to display only percentage data labels by enabling the ShowPercentage property and disabling raw values, then saves the file as an .xlsx workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");

            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            // Add a pie chart to the worksheet
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = worksheet.Charts.Add(ChartType.Pie, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Enable data labels and configure them to show percentages
            DataLabels dataLabels = chart.NSeries[0].DataLabels;
            dataLabels.ShowPercentage = true;          // Show percentage values
            dataLabels.ShowValue = false;              // Hide raw values (optional)

            // Save the workbook to a file
            string outputPath = "ChartShowPercentage.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
