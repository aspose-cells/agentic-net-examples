// Title: Resizing chart data label shapes after applying superscript to part of the label text with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# resize chart data label shape after superscript formatting | set IsResizeShapeToFitText true for chart data labels using Aspose.Cells .NET | apply partial superscript to a chart data label and auto‑fit the shape in Aspose.Cells | disable AutoScaleFont and set custom width/height for chart data labels in C# Aspose.Cells | example code for formatting part of a chart data label as superscript with Aspose.Cells
// Tags: chart data label superscript Aspose.Cells | auto‑fit data label shape Aspose.Cells | IsResizeShapeToFitText property C# | disable AutoScaleFont chart labels Aspose.Cells | manual data label dimensions Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ResizeDataLabelShapesDemo
{
    // This C# example creates a workbook, adds a column chart, enables data labels, applies superscript formatting to the first character of each label via the Characters API, sets IsResizeShapeToFitText to true so the label shape auto‑fits the new formatting, disables AutoScaleFont to keep the font size constant, and optionally shows how to set explicit width and height for data label shapes before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for a simple column chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Alpha");
            sheet.Cells["A3"].PutValue("Beta");
            sheet.Cells["A4"].PutValue("Gamma");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Sample Column Chart";

            // Set the data range for the series
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Enable data labels for the first series
            DataLabels seriesLabels = chart.NSeries[0].DataLabels;
            seriesLabels.ShowValue = true;
            seriesLabels.Position = LabelPositionType.Center;

            // Apply superscript style to the first character of each data label
            // and then resize the label shape to fit the new formatting.
            foreach (ChartPoint point in chart.NSeries[0].Points)
            {
                // Access the DataLabels of the individual point
                DataLabels pointLabel = point.DataLabels;

                // Ensure the label has some text (the value will be shown)
                // Apply superscript to the first character (index 0, length 1)
                // Characters method returns a Characters object that allows font manipulation
                pointLabel.Characters(0, 1).Font.IsSuperscript = true;

                // After changing the font style, let the shape auto‑fit the text.
                // Setting IsResizeShapeToFitText to true forces the shape to recalculate its size.
                pointLabel.IsResizeShapeToFitText = true;

                // Optionally, you can also turn off auto‑scaling of the font so the text size stays constant.
                pointLabel.AutoScaleFont = false;

                // If you prefer a manual size, you can disable auto‑fit and set Width/Height explicitly:
                // pointLabel.IsResizeShapeToFitText = false;
                // pointLabel.Width = 80;   // points
                // pointLabel.Height = 30; // points
            }

            // Save the workbook to a file
            string outputPath = "ResizeDataLabelShapesDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
