// Title: Resize data label shapes and set a fixed width for stacked column chart labels in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set fixed width for stacked column chart data labels | prevent data label shape from auto‑resizing in an Aspose.Cells chart | shrink font automatically for long data label text in Aspose.Cells stacked column chart | increase data label text length without changing label size using Aspose.Cells .NET | adjust chart point label width and enable auto‑scale font in Aspose.Cells
// Tags: stacked column chart data label width Aspose.Cells | disable automatic label shape resize Aspose.Cells | auto scale font for chart data labels .NET | fixed width data labels Aspose.Cells chart | chart point label customization Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds sample data, builds a stacked column chart, enables data labels, assigns a longer text to each point, disables automatic shape resizing, sets a fixed label width of 150 points, turns on auto‑scaling of the font, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Fill the worksheet with sample data for a stacked column chart.
            // -----------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Series1");
            worksheet.Cells["C1"].PutValue("Series2");

            worksheet.Cells["A2"].PutValue("Q1");
            worksheet.Cells["A3"].PutValue("Q2");
            worksheet.Cells["A4"].PutValue("Q3");

            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            worksheet.Cells["C2"].PutValue(15);
            worksheet.Cells["C3"].PutValue(25);
            worksheet.Cells["C4"].PutValue(35);

            // -----------------------------------------------------------------
            // 3. Add a stacked column chart.
            // -----------------------------------------------------------------
            // Use the correct ChartType enum value for a stacked column chart.
            int chartIndex = worksheet.Charts.Add(ChartType.ColumnStacked, 5, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data range for the series and categories.
            chart.NSeries.Add("B2:C4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Enable data labels for each series and set a default position.
            foreach (Series series in chart.NSeries)
            {
                series.DataLabels.ShowValue = true;
                series.DataLabels.Position = LabelPositionType.Center;
            }

            // -----------------------------------------------------------------
            // 4. Increase the label text length and resize the label shapes.
            // -----------------------------------------------------------------
            foreach (Series series in chart.NSeries)
            {
                foreach (ChartPoint point in series.Points)
                {
                    // Create a longer label text.
                    point.DataLabels.Text = "Long label for data point";

                    // Prevent the shape from automatically resizing to fit the text.
                    point.DataLabels.IsResizeShapeToFitText = false;

                    // Set a fixed width (in points – 1/4000 of the chart area).
                    // Although Width is obsolete, it still works for this example.
                    point.DataLabels.Width = 150;

                    // Allow the font size to shrink if the text still does not fit.
                    point.DataLabels.AutoScaleFont = true;
                }
            }

            // -----------------------------------------------------------------
            // 5. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "StackedColumnDataLabelsResized.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
