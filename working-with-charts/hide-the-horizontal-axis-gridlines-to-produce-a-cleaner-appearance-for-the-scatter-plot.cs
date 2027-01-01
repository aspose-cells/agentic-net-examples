// Title: How to hide the horizontal axis gridlines in a scatter chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide X axis gridlines in scatter chart | remove major gridlines from horizontal axis with Aspose.Cells .NET | disable value axis gridlines in a scatter plot programmatically using Aspose.Cells | C# code to turn off chart gridlines in an Aspose.Cells workbook | Aspose.Cells hide horizontal gridlines while keeping vertical gridlines in scatter chart
// Tags: scatter chart hide horizontal gridlines Aspose.Cells | value axis major gridlines visibility C# | Aspose.Cells chart axis formatting .NET | disable X‑axis gridlines programmatically | gridlines customization in Excel workbook C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a new workbook, populates columns A and B with X‑Y data, adds a scatter chart, assigns the data series, and then hides the horizontal (X‑axis) major gridlines by setting chart.ValueAxis.MajorGridLines.IsVisible to false before saving the file as ScatterChart_HideHorizontalGridlines.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for a scatter plot (X values in column A, Y values in column B)
            cells["A1"].PutValue("X");
            cells["B1"].PutValue("Y");
            cells["A2"].PutValue(1);
            cells["B2"].PutValue(2);
            cells["A3"].PutValue(2);
            cells["B3"].PutValue(4);
            cells["A4"].PutValue(3);
            cells["B4"].PutValue(6);
            cells["A5"].PutValue(4);
            cells["B5"].PutValue(8);
            cells["A6"].PutValue(5);
            cells["B6"].PutValue(10);

            // Add a scatter chart to the worksheet
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Scatter, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the scatter series (X and Y values)
            // The first parameter is the range for X values, the second for Y values
            chart.NSeries.Add("A2:A6", false);
            chart.NSeries[0].Values = "B2:B6";

            // Optional: give the series a name
            chart.NSeries[0].Name = "Sample Series";

            // Hide horizontal axis (X‑axis) major gridlines
            // In a scatter chart both axes are value axes; the horizontal axis is the X‑axis (ValueAxis)
            chart.ValueAxis.MajorGridLines.IsVisible = false;
            // If you also want to hide minor gridlines, uncomment the following line:
            // chart.ValueAxis.MinorGridLines.IsVisible = false;

            // Ensure the vertical axis gridlines remain visible (or hide them similarly if desired)
            // chart.CategoryAxis.MajorGridLines.IsVisible = false; // for Y‑axis in other chart types

            // Save the workbook
            string outputPath = "ScatterChart_HideHorizontalGridlines.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
