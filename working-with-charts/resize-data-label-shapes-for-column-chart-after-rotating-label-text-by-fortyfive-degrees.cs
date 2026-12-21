// Title: Rotate column chart data label text 45° and set a fixed label size using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# rotate column chart data label 45 degrees and keep shape size | how to set custom width and height for data label shapes in an Aspose.Cells chart | disable automatic resizing of rotated data labels with Aspose.Cells .NET | make data label background transparent after rotating labels in Aspose.Cells | adjust data label dimensions after applying rotation in a column chart using Aspose.Cells
// Tags: DataLabels rotation Aspose.Cells | set data label width height Aspose.Cells | disable data label auto resize Aspose.Cells | transparent data label background Aspose.Cells | column chart data label customization .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ResizeDataLabelShapes
{
    // The example creates a workbook, adds a column chart with sample data, enables data labels for the series, rotates each label 45 degrees, disables automatic shape resizing, assigns a fixed width of 80 points and height of 30 points, sets the label background to transparent, and saves the file as ResizedRotatedDataLabels.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // 1. Populate sample data for a column chart
            // -------------------------------------------------
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B2"].PutValue(15);
            sheet.Cells["B3"].PutValue(30);
            sheet.Cells["B4"].PutValue(45);

            // -------------------------------------------------
            // 2. Add a column chart
            // -------------------------------------------------
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the series
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // -------------------------------------------------
            // 3. Enable data labels for the first series
            // -------------------------------------------------
            Series series = chart.NSeries[0];
            DataLabels seriesLabels = series.DataLabels;
            seriesLabels.ShowValue = true;               // Show the numeric value
            seriesLabels.Position = LabelPositionType.Center;

            // -------------------------------------------------
            // 4. Rotate each data label 45 degrees and resize the shape
            // -------------------------------------------------
            foreach (ChartPoint point in series.Points)
            {
                // Access the DataLabels object for the individual point
                DataLabels pointLabel = point.DataLabels;

                // Rotate the text 45 degrees clockwise
                pointLabel.RotationAngle = 45; // ChartTextFrame property inherited by DataLabels

                // Prevent the shape from auto‑resizing to fit the rotated text
                pointLabel.IsResizeShapeToFitText = false;

                // Set a fixed size that comfortably contains the rotated text
                // Width and Height are measured in points (1/72 inch)
                pointLabel.Width = 80;   // Adjust as needed
                pointLabel.Height = 30;  // Adjust as needed

                // Optional: make the background transparent so only the text is visible
                pointLabel.BackgroundMode = BackgroundMode.Transparent;
            }

            // -------------------------------------------------
            // 5. Save the workbook
            // -------------------------------------------------
            string outFile = "ResizedRotatedDataLabels.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outFile}");
        }
    }
}
