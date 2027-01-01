// Title: Automatically resize chart data label shapes to fit custom text using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# resize data label shape to fit text | set custom data label text and auto‑fit shape in a chart with Aspose.Cells | enable IsResizeShapeToFitText and AutoScaleFont for chart points in .NET | update column chart point labels from cell values and auto resize shape Aspose.Cells | example of chart data label auto size for column chart in C#
// Tags: chart data label auto resize Aspose.Cells | IsResizeShapeToFitText property C# | AutoScaleFont chart labels .NET | custom data label text chart point Aspose.Cells | column chart label customization Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds a column chart, enables data labels, and then iterates through each chart point to assign custom label text derived from the worksheet cells. It activates IsResizeShapeToFitText and AutoScaleFont so each label shape automatically resizes to fit the new text, and saves the result as DataLabelsAutoResize.xlsx.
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
            sheet.Cells["A2"].PutValue("Alpha");
            sheet.Cells["B2"].PutValue(15);
            sheet.Cells["A3"].PutValue("Beta");
            sheet.Cells["B3"].PutValue(30);
            sheet.Cells["A4"].PutValue("Gamma");
            sheet.Cells["B4"].PutValue(45);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the series
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Enable data labels for the first series
            DataLabels seriesLabels = chart.NSeries[0].DataLabels;
            seriesLabels.ShowValue = true;               // show the numeric value
            seriesLabels.Position = LabelPositionType.Center;

            // Update each point's data label text and enable auto‑resize
            var points = chart.NSeries[0].Points;
            for (int i = 0; i < points.Count; i++)
            {
                ChartPoint point = points[i];

                // Retrieve the original value from the corresponding cell (B2, B3, B4)
                var cell = sheet.Cells[i + 1, 1]; // Row index starts at 0, column B is index 1
                string originalValue = cell.Value?.ToString() ?? string.Empty;

                // Set custom label text
                point.DataLabels.Text = $"Val: {originalValue}";

                // Enable automatic shape resizing to fit the text
                point.DataLabels.IsResizeShapeToFitText = true;

                // Allow the font to scale automatically when the shape size changes
                point.DataLabels.AutoScaleFont = true;
            }

            // Save the workbook
            string outFile = "DataLabelsAutoResize.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
