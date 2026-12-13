// Title: How to resize data label shapes in a bubble chart after increasing bubble scale with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells resize bubble chart data label shape after setting BubbleScale | set fixed width and height for bubble chart data labels using Aspose.Cells .NET | disable automatic shape-to-text fitting for chart data labels in Aspose.Cells | increase bubble size scaling and change label background opacity with Aspose.Cells | Aspose.Cells example for customizing bubble chart data label appearance in C#
// Tags: bubble chart data label shape resizing Aspose.Cells | bubble scale percentage setting Aspose.Cells .NET | data label auto shape fit disabled Aspose.Cells | fixed label dimensions Aspose.Cells chart | opaque label background Aspose.Cells bubble chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The sample creates a workbook, fills X, Y, and size columns, adds a bubble chart, sets the series BubbleScale to 200%, shows value data labels centered, disables automatic shape‑to‑text fitting, assigns each label a fixed width of 60 and height of 30, applies an opaque background fill, and saves the result as BubbleChart_DataLabelResize.xlsx using Aspose.Cells for .NET (C#).
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Populate data for a bubble chart
            // ------------------------------------------------------------
            sheet.Cells["A1"].PutValue("X");
            sheet.Cells["B1"].PutValue("Y");
            sheet.Cells["C1"].PutValue("Size");

            // Sample data (10 points)
            for (int i = 2; i <= 11; i++)
            {
                sheet.Cells[$"A{i}"].PutValue(i - 1);                 // X values 1..10
                sheet.Cells[$"B{i}"].PutValue((i - 1) * 2);          // Y values 2,4,...20
                sheet.Cells[$"C{i}"].PutValue((i - 1) * 5);          // Size values 5,10,...50
            }

            // ------------------------------------------------------------
            // 2. Add a bubble chart
            // ------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Bubble, 13, 0, 30, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Add a series and bind data
            int seriesIdx = chart.NSeries.Add("B2:B11", true); // Y values
            Series series = chart.NSeries[seriesIdx];
            series.XValues = "A2:A11";
            series.BubbleSizes = "C2:C11";

            // Increase bubble size globally to test scaling (0‑300)
            series.BubbleScale = 200; // 200% of default size

            // Show data labels (value) for each point
            series.DataLabels.ShowValue = true;
            series.DataLabels.Position = LabelPositionType.Center;

            // ------------------------------------------------------------
            // 3. Resize each data label shape after bubble scaling
            // ------------------------------------------------------------
            foreach (ChartPoint point in series.Points)
            {
                DataLabels dl = point.DataLabels;

                // Disable automatic shape‑to‑text fitting
                dl.IsResizeShapeToFitText = false;

                // Set a fixed size for the label (example values)
                dl.Width = 60;
                dl.Height = 30;

                // Make the background visible
                dl.BackgroundMode = BackgroundMode.Opaque;
                dl.Area.FillFormat.Pattern = FillPattern.Solid;
                // Optional: set a background color if the API supports it
                // dl.Area.FillFormat.ForeColor = System.Drawing.Color.FromArgb(255, 255, 200);
            }

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            string outFile = "BubbleChart_DataLabelResize.xlsx";
            workbook.Save(outFile);
            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
