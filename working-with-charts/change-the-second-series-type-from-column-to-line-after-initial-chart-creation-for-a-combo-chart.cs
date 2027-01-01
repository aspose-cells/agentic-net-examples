// Title: Convert the second data series to a line series in an Aspose.Cells combo chart (C#)
// Common Searches: Aspose.Cells C# change series type to line after chart creation | how to create a combo chart with column and line series using Aspose.Cells .NET | set second series to plot on secondary axis in Aspose.Cells chart | programmatically modify chart series type with Aspose.Cells C# example | customize line marker appearance for a combo chart in Aspose.Cells
// Tags: chart series type conversion Aspose.Cells | combo chart column and line series Aspose.Cells | secondary axis plotting Aspose.Cells chart | line series marker customization Aspose.Cells | C# Aspose.Cells chart manipulation

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sample category and two data series, builds a column chart, then changes the second series to a line type, optionally plots it on a secondary axis, customizes its marker to a red circle, and saves the file as a combo chart workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Series1");
            worksheet.Cells["C1"].PutValue("Series2");

            string[] categories = { "Q1", "Q2", "Q3", "Q4" };
            int[] series1Values = { 10, 20, 30, 40 };
            int[] series2Values = { 15, 25, 35, 45 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                worksheet.Cells[row, 0].PutValue(categories[i]);      // Column A
                worksheet.Cells[row, 1].PutValue(series1Values[i]);   // Column B
                worksheet.Cells[row, 2].PutValue(series2Values[i]);   // Column C
            }

            // Add a column chart that will become a combo chart
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Add the first series (default column type)
            chart.NSeries.Add("B2:B5", true);

            // Add the second series (default column type)
            chart.NSeries.Add("C2:C5", true);

            // Set the category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A5";

            // Change the second series from Column to Line to create a combo chart
            Series secondSeries = chart.NSeries[1]; // Index 1 = second series
            secondSeries.Type = ChartType.Line;    // Switch type to Line
            secondSeries.PlotOnSecondAxis = true;  // Optional: plot on secondary axis

            // Customize marker appearance for the line series
            secondSeries.Marker.MarkerStyle = ChartMarkerType.Circle;
            secondSeries.Marker.ForegroundColor = Color.Red;
            // Note: The 'Size' property is not available in the current Aspose.Cells version,
            // so it is omitted to ensure compilation.

            // Save the workbook
            string outputPath = "ComboChart_SecondSeriesLine.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
