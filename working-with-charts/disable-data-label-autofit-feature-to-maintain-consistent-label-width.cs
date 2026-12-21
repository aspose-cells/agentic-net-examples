// Title: How to disable auto‑fit for chart data labels and set a fixed width using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# disable data label auto resize in column chart | Set a constant width for chart data labels with Aspose.Cells .NET | How to keep chart data label size consistent in Aspose.Cells | C# Aspose.Cells chart label width property example | Prevent data label shape from resizing to fit text in Aspose.Cells
// Tags: disable data label auto resize Aspose.Cells | fixed width chart data labels C# | chart data label size control Aspose.Cells | column chart label formatting Aspose.Cells | Aspose.Cells set data label width | chart point data label settings Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The example creates a workbook, adds a column chart, shows values on data labels, disables the auto‑fit behavior by setting IsResizeShapeToFitText to false, assigns a fixed label width of 60 points, applies the same settings to each chart point, and saves the file as ChartDataLabels_NoAutoFit.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate sample data for the chart
        worksheet.Cells["A1"].PutValue("Category");
        worksheet.Cells["B1"].PutValue("Value");
        worksheet.Cells["A2"].PutValue("Alpha");
        worksheet.Cells["B2"].PutValue(30);
        worksheet.Cells["A3"].PutValue("Beta");
        worksheet.Cells["B3"].PutValue(45);
        worksheet.Cells["A4"].PutValue("Gamma");
        worksheet.Cells["B4"].PutValue(20);

        // Add a column chart to the worksheet
        int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
        Chart chart = worksheet.Charts[chartIndex];

        // Set the data range for the series and categories
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Access the DataLabels object of the first series
        DataLabels seriesDataLabels = chart.NSeries[0].DataLabels;
        seriesDataLabels.ShowValue = true;                     // Show the numeric value
        seriesDataLabels.Position = LabelPositionType.Center;  // Position the label

        // Disable the auto‑fit (auto‑resize) feature for data labels
        seriesDataLabels.IsResizeShapeToFitText = false;
        // Set a fixed width (in points) to keep label width consistent
        seriesDataLabels.Width = 60; // Adjust as needed for your layout

        // Ensure each individual point inherits the same settings (optional but safe)
        foreach (ChartPoint point in chart.NSeries[0].Points)
        {
            point.DataLabels.IsResizeShapeToFitText = false;
            point.DataLabels.Width = 60;
        }

        // Save the workbook to a file
        string outputPath = "ChartDataLabels_NoAutoFit.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}
