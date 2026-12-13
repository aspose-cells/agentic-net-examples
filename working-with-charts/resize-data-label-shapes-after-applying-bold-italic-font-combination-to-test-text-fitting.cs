// Title: Resize data label shapes to fit bold and italic text in an Aspose.Cells column chart using C#
// Common Searches: Aspose.Cells C# resize chart data label shape after setting bold and italic font | how to make data label shape auto‑adjust to longer text in a column chart with Aspose.Cells | C# example for enabling IsResizeShapeToFitText on chart data labels in Aspose.Cells | set custom width and auto‑resize data labels in Aspose.Cells column chart | apply bold and italic styling to chart data labels and fit text in .NET
// Tags: chart data label auto resize Aspose.Cells | bold italic font for chart data labels C# | IsResizeShapeToFitText property Aspose.Cells | column chart data label shape width .NET | custom text fitting in chart data labels Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ResizeDataLabelShapesDemo
{
    // The example creates a workbook, adds a column chart, enables data labels, assigns a longer text string, applies bold and italic formatting, sets an initial label width, activates IsResizeShapeToFitText to auto‑resize the label shape, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Alpha");
                worksheet.Cells["A3"].PutValue("Beta");
                worksheet.Cells["A4"].PutValue("Gamma");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(15);
                worksheet.Cells["B3"].PutValue(30);
                worksheet.Cells["B4"].PutValue(45);

                // Add a column chart
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 12);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Enable data labels for the first series
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = true;
                series.DataLabels.Position = LabelPositionType.Center;

                // Apply bold and italic font to each data label and enable auto‑resize
                foreach (ChartPoint point in series.Points)
                {
                    // Set a custom text that is longer than the default width
                    point.DataLabels.Text = "Bold & Italic Sample Text";

                    // Apply bold and italic style
                    point.DataLabels.Font.IsBold = true;
                    point.DataLabels.Font.IsItalic = true;

                    // Ensure the shape resizes to fully contain the text
                    point.DataLabels.IsResizeShapeToFitText = true;

                    // Optionally set a small initial width to demonstrate resizing
                    point.DataLabels.Width = 40; // width in points
                }

                // Save the workbook
                string outputPath = "ResizeDataLabelShapesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
