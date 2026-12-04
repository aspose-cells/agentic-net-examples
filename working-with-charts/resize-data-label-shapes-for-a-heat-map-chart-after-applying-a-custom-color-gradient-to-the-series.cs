// Title: How to resize data label shapes in a heat‑map style column chart after applying a two‑color vertical gradient using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set fixed width and height for chart point data labels | Resize data label shapes in a column chart after applying gradient fill with Aspose.Cells | Disable auto‑size of data labels for heat map chart using Aspose.Cells .NET | Apply two‑color vertical gradient to series and customize data label appearance in Aspose.Cells | Change background and border of chart data labels in C# Aspose.Cells example
// Tags: fixed-size data labels for chart points Aspose.Cells | two‑color vertical gradient fill series Aspose.Cells | prevent auto‑resize of chart data label shapes Aspose.Cells | transparent background with border on chart data labels Aspose.Cells | column chart used as heat map Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for GradientStyleType and FillFormat APIs

namespace HeatMapDataLabelResize
{
    // The example creates a workbook, fills a 5×5 matrix, adds a column chart (used as a heat‑map), applies a vertical two‑color gradient to the series fill, enables centered data labels, then iterates over each chart point to turn off automatic shape resizing, sets each label to a fixed width of 40 points and height of 20 points, makes the background transparent, adds a visible black border, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for a heat map (5x5 matrix)
                // First column will hold category names
                for (int row = 0; row < 5; row++)
                {
                    worksheet.Cells[row, 0].PutValue($"Category {row + 1}");
                    for (int col = 0; col < 5; col++)
                    {
                        // Simple numeric data; you can replace with any values you need
                        worksheet.Cells[row, col + 1].PutValue((row + 1) * (col + 1));
                    }
                }

                // Add a column chart (used as a substitute for HeatMap) to the worksheet
                // Position: from row 0, column 6 to row 20, column 15
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 0, 6, 20, 15);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the series (values) and categories (row headers)
                // Values range: B1:F5, Category range: A1:A5
                chart.NSeries.Add("B1:F5", true);
                chart.NSeries.CategoryData = "A1:A5";

                // Apply a custom two‑color vertical gradient to the series fill
                Series series = chart.NSeries[0];
                // FillFormat.SetTwoColorGradient requires a variant argument (use 1 as default)
                series.Area.FillFormat.SetTwoColorGradient(
                    Color.LightBlue,
                    Color.DarkBlue,
                    GradientStyleType.Vertical,
                    1);

                // Enable data labels for the series so that each point shows its value
                series.DataLabels.ShowValue = true;
                series.DataLabels.Position = LabelPositionType.Center;

                // Resize each data label shape (point‑level) after the gradient is applied
                foreach (ChartPoint point in series.Points)
                {
                    // Prevent the shape from auto‑resizing to fit the text
                    point.DataLabels.IsResizeShapeToFitText = false;

                    // Set explicit width and height for the data label shape (in points)
                    point.DataLabels.Width = 40;   // width in points
                    point.DataLabels.Height = 20;  // height in points

                    // Optional: change background or border of the label
                    point.DataLabels.BackgroundMode = BackgroundMode.Transparent;
                    point.DataLabels.Border.IsVisible = true;
                    point.DataLabels.Border.Color = Color.Black;
                }

                // Save the workbook to a file
                string outputPath = "HeatMapDataLabelsResized.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
