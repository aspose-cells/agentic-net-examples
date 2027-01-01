// Title: How to apply a vertical two‑color gradient (white to gray) to a chart’s plot area using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set vertical gradient fill on chart plot area | Aspose.Cells FillFormat SetTwoColorGradient example for chart background | Apply white to gray gradient to Excel chart area with Aspose.Cells .NET | How to hide chart plot area border and add gradient using Aspose.Cells | Create column chart with gradient-filled plot area in C# Aspose.Cells
// Tags: Aspose.Cells gradient fill for chart area | SetTwoColorGradient FillFormat C# | vertical two‑color gradient fill | white to gray chart background gradient | remove plot area border Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds sample data, inserts a column chart, accesses the chart's PlotArea, and uses FillFormat.SetTwoColorGradient to apply a vertical white‑to‑gray gradient while hiding the plot area border, then saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        // Initialize a new workbook
        Workbook workbook = new Workbook();

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Populate some sample data for the chart
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["B1"].PutValue("Value");
        sheet.Cells["A2"].PutValue("Jan");
        sheet.Cells["A3"].PutValue("Feb");
        sheet.Cells["A4"].PutValue("Mar");
        sheet.Cells["B2"].PutValue(120);
        sheet.Cells["B3"].PutValue(150);
        sheet.Cells["B4"].PutValue(180);

        // Add a column chart to the worksheet
        int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart chart = sheet.Charts[chartIndex];

        // Set the data range for the chart
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Access the PlotArea of the chart
        PlotArea plotArea = chart.PlotArea;

        // Apply a vertical two‑color gradient fill to the plot area:
        //   - Top color: White
        //   - Bottom color: Gray
        //   - Gradient style: Vertical
        //   - Variant: 1 (standard vertical gradient)
        FillFormat fill = plotArea.Area.FillFormat;
        fill.SetTwoColorGradient(Color.White, Color.Gray, GradientStyleType.Vertical, 1);

        // Optional: make sure the gradient is visible (no line)
        plotArea.Border.IsVisible = false;

        // Save the workbook
        string outputPath = "ChartGradientFill.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved to {outputPath}");
    }
}
