// Title: How to assign a custom data label to the first point of each series in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set custom label for first point of each series in a column chart | programmatically change chart point data label in Aspose.Cells using a loop | C# assign custom text to the first data point of a series in Aspose.Cells | hide default data label components and add custom text with Aspose.Cells chart API | style font and background of specific chart point labels in Aspose.Cells
// Tags: set custom chart point label Aspose.Cells C# | first data point label customization Aspose.Cells | chart series point data label styling Aspose.Cells | column chart data label modification Aspose.Cells | Aspose.Cells chart point label font settings

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsCustomLabelExample
{
    // The example loads or creates a workbook, adds a column chart with two series, then iterates through each chart and its series. For each series it retrieves the first data point, disables the default label elements, assigns a custom text such as "Series 1 First", applies bold dark‑blue font styling and a transparent background, and finally saves the workbook as CustomLabelResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (if it exists). If not, we will create a workbook with sample data.
            string sourcePath = "SourceData.xlsx";
            Workbook workbook;

            if (System.IO.File.Exists(sourcePath))
            {
                // Load existing workbook
                workbook = new Workbook(sourcePath);
                Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
            }
            else
            {
                // Create a new workbook with sample data for demonstration
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Sample categories
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["A2"].PutValue("Jan");
                ws.Cells["A3"].PutValue("Feb");
                ws.Cells["A4"].PutValue("Mar");

                // Series 1 values
                ws.Cells["B1"].PutValue("Series 1");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["B3"].PutValue(20);
                ws.Cells["B4"].PutValue(30);

                // Series 2 values
                ws.Cells["C1"].PutValue("Series 2");
                ws.Cells["C2"].PutValue(15);
                ws.Cells["C3"].PutValue(25);
                ws.Cells["C4"].PutValue(35);

                // Add a column chart
                int chartIndex = ws.Charts.Add(ChartType.Column, 6, 0, 20, 12);
                Chart chart = ws.Charts[chartIndex];

                // Add both series to the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries[0].Name = "Series 1";
                chart.NSeries.Add("C2:C4", true);
                chart.NSeries[1].Name = "Series 2";

                // Set category (X) axis data
                chart.NSeries.CategoryData = "A2:A4";

                Console.WriteLine("Created sample workbook with a column chart.");
            }

            // Assume we work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure there is at least one chart
            if (worksheet.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the worksheet. Exiting.");
                return;
            }

            // Process each chart in the worksheet (usually there is only one)
            for (int c = 0; c < worksheet.Charts.Count; c++)
            {
                Chart chart = worksheet.Charts[c];
                Console.WriteLine($"Processing Chart #{c + 1} of type {chart.Type}.");

                // Loop through each series in the chart
                for (int s = 0; s < chart.NSeries.Count; s++)
                {
                    Series series = chart.NSeries[s];
                    Console.WriteLine($"  Series #{s + 1} - \"{series.Name}\" has {series.Points.Count} points.");

                    if (series.Points.Count == 0)
                    {
                        Console.WriteLine("    No points in this series, skipping.");
                        continue;
                    }

                    // Get the first data point (index 0)
                    ChartPoint firstPoint = series.Points[0];

                    // Access its DataLabels object (read‑only property, but its members are mutable)
                    DataLabels pointLabel = firstPoint.DataLabels;

                    // Ensure the label is visible
                    pointLabel.ShowValue = false;          // we don't want the numeric value
                    pointLabel.ShowCategoryName = false;
                    pointLabel.ShowSeriesName = false;
                    pointLabel.ShowPercentage = false;

                    // Assign a custom text
                    string customText = $"Series {s + 1} First";
                    pointLabel.Text = customText;

                    // Optional: style the label (font, color, background)
                    pointLabel.Font.Color = Color.DarkBlue;
                    pointLabel.Font.IsBold = true;
                    pointLabel.Font.Size = 10;
                    pointLabel.BackgroundMode = BackgroundMode.Transparent;

                    Console.WriteLine($"    Assigned custom label \"{customText}\" to the first point.");
                }
            }

            // Save the modified workbook
            string outputPath = "CustomLabelResult.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}
