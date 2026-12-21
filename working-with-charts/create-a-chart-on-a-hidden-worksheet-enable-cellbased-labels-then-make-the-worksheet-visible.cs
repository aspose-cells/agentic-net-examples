// Title: Create a column chart on a hidden worksheet, apply cell‑based data labels, and unhide the sheet with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add column chart to a hidden worksheet and use cell range for data labels | how to enable linked source data labels for a chart series in Aspose.Cells .NET | unhide a worksheet after generating a chart using Aspose.Cells C# | set custom label text from cells for Aspose.Cells chart series | create chart on hidden sheet then make sheet visible Aspose.Cells example
// Tags: hidden worksheet chart generation Aspose.Cells | cell‑range data labels Aspose.Cells | linked source range chart labels .NET | unhide worksheet after chart Aspose.Cells | column chart with custom cell labels C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The sample creates a new Workbook, adds a hidden worksheet named "ChartSheet", fills columns A‑C with categories, values, and custom label text, inserts a column chart referencing the data, enables cell‑based data labels linked to the range C2:C4 with a blue font, makes the worksheet visible again, and saves the file as ChartOnHiddenSheet.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add a new worksheet that will hold the chart and hide it
            Worksheet chartSheet = workbook.Worksheets.Add("ChartSheet");
            chartSheet.IsVisible = false; // hide the worksheet

            // Populate sample data
            chartSheet.Cells["A1"].PutValue("Category");
            chartSheet.Cells["B1"].PutValue("Value");
            chartSheet.Cells["C1"].PutValue("Label");

            chartSheet.Cells["A2"].PutValue("A");
            chartSheet.Cells["A3"].PutValue("B");
            chartSheet.Cells["A4"].PutValue("C");

            chartSheet.Cells["B2"].PutValue(10);
            chartSheet.Cells["B3"].PutValue(20);
            chartSheet.Cells["B4"].PutValue(30);

            chartSheet.Cells["C2"].PutValue("Ten units");
            chartSheet.Cells["C3"].PutValue("Twenty units");
            chartSheet.Cells["C4"].PutValue("Thirty units");

            // Add a chart to the hidden worksheet
            int chartIndex = chartSheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = chartSheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);          // values
            chart.NSeries.CategoryData = "A2:A4";      // categories

            // Enable cell‑based data labels
            Series series = chart.NSeries[0];
            series.DataLabels.ShowValue = true;        // show the numeric value
            series.DataLabels.ShowCellRange = true;    // enable cell‑range labels
            series.DataLabels.LinkedSource = "C2:C4";  // range that contains the custom labels
            series.DataLabels.Font.Color = Color.Blue;

            // Make the worksheet visible again
            chartSheet.IsVisible = true;

            // Save the workbook
            workbook.Save("ChartOnHiddenSheet.xlsx", SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
