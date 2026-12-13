// Title: Resize data label shapes with fixed width and height after enabling text wrap for multi‑line labels in an Aspose.Cells column chart (C#)
// Common Searches: C# Aspose.Cells set fixed width and height for chart data labels with text wrap | How to prevent automatic resizing of data label shapes in an Aspose.Cells column chart | Aspose.Cells multi‑line data labels enable text wrap and manually size labels | Resize data label shapes after applying IsTextWrapped in Aspose.Cells C# example | Set custom size for individual point data labels in an Aspose.Cells chart | Aspose.Cells chart data label dimensions when using multi‑line text
// Tags: set fixed data label dimensions Aspose.Cells C# | enable text wrap data labels chart Aspose.Cells | disable auto resize shape data label Aspose.Cells | custom multi‑line chart data labels Aspose.Cells | column chart data label size Aspose.Cells | chart point data label sizing C# Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DataLabelResizeDemo
{
    // The example creates a workbook, adds a column chart, enables text wrapping for data labels, disables automatic shape resizing, assigns a fixed width and height to each label (both series‑level and point‑level), sets multi‑line label text, auto‑fits rows, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(15000);
                sheet.Cells["B3"].PutValue(23000);
                sheet.Cells["B4"].PutValue(18000);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 12);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Enable data labels for the first series
                DataLabels seriesLabels = chart.NSeries[0].DataLabels;
                seriesLabels.ShowValue = true;
                seriesLabels.IsTextWrapped = true;               // Enable text wrapping
                seriesLabels.IsResizeShapeToFitText = false;     // Prevent automatic resizing
                seriesLabels.Width = 80;                         // Fixed width (points)
                seriesLabels.Height = 40;                        // Fixed height (points)

                // Apply custom multi‑line text to each point's data label
                int pointCount = chart.NSeries[0].Points.Count;
                for (int i = 0; i < pointCount; i++)
                {
                    ChartPoint point = chart.NSeries[0].Points[i];

                    // Configure individual data label
                    point.DataLabels.IsTextWrapped = true;
                    point.DataLabels.IsResizeShapeToFitText = false;
                    point.DataLabels.Width = 80;
                    point.DataLabels.Height = 40;

                    // Retrieve the corresponding cell value for the label
                    double cellValue = sheet.Cells[$"B{i + 2}"].DoubleValue;

                    // Set multi‑line label text
                    point.DataLabels.Text = $"Value: {cellValue}\n(Quarter {i + 1})\nTarget Met";
                }

                // Auto‑fit rows so wrapped text is fully visible
                sheet.AutoFitRows();

                // Save the workbook
                string outputPath = "DataLabelsResizeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
