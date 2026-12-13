// Title: Resize individual data label shapes with transparent background in a column chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set fixed width and height for chart data labels | How to disable auto‑fit of data label shapes in an Aspose.Cells column chart | Apply transparent background to chart data labels and add a visible border with Aspose.Cells | Programmatically resize data label shapes in Aspose.Cells .NET API | Change font color of chart data labels after setting transparent fill in Aspose.Cells
// Tags: fixed data label dimensions Aspose.Cells | transparent data label fill Aspose.Cells | data label auto‑fit disable Aspose.Cells | data label border styling Aspose.Cells | chart data label font color Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ResizeDataLabelShapesDemo
{
    // This example creates a workbook, adds a column chart, enables a transparent background for the series' data labels, makes the label border visible, disables automatic shape resizing, assigns a custom width and height to each data label, and sets the font color and size before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["A3"].PutValue("Banana");
            worksheet.Cells["A4"].PutValue("Cherry");

            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["B2"].PutValue(30);
            worksheet.Cells["B3"].PutValue(45);
            worksheet.Cells["B4"].PutValue(25);

            // Add a column chart
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Access the first series' data labels
            DataLabels dataLabels = chart.NSeries[0].DataLabels;

            // Enable data label background color (transparent fill to test contrast)
            dataLabels.BackgroundMode = BackgroundMode.Transparent;
            // Optionally set a border so the label shape is visible against the chart
            dataLabels.Border.IsVisible = true;
            dataLabels.Border.Color = Color.DarkGray;

            // Show the value inside each data label
            dataLabels.ShowValue = true;
            dataLabels.Position = LabelPositionType.Center;

            // Resize each data label shape manually
            foreach (ChartPoint point in chart.NSeries[0].Points)
            {
                // Disable automatic resizing to fit text
                point.DataLabels.IsResizeShapeToFitText = false;

                // Set a custom size that is smaller than the default auto‑fit size
                point.DataLabels.Width = 60;   // width in points (1/4000 of chart area)
                point.DataLabels.Height = 30;  // height in points

                // Set font color for better contrast with transparent background
                point.DataLabels.Font.Color = Color.Black;
                point.DataLabels.Font.Size = 10;
            }

            // Save the workbook to a file
            string outputPath = "ResizeDataLabels.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
