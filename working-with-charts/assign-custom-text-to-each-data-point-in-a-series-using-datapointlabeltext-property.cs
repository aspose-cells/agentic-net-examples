// Title: Assign custom text and styling to each data point in a column chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom label text for each point in a column chart | How to change data point label text and style in an Aspose.Cells chart | C# example for assigning custom data labels to a column chart series using Aspose.Cells | Aspose.Cells chart point DataLabels.Text usage in .NET | Set outside end position for data labels in an Aspose.Cells column chart
// Tags: custom data point labels Aspose.Cells | column chart data label formatting C# | ChartPoint.DataLabels.Text property | outside end label position Aspose.Cells | data label font styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDataPointLabelDemo
{
    // The example creates a workbook, fills it with category and value data, adds a column chart, disables the default value labels, and then iterates over each ChartPoint to assign a custom text label, position the label outside the end of the column, and apply dark‑blue bold font styling before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Alpha");
                cells["A3"].PutValue("Beta");
                cells["A4"].PutValue("Gamma");
                cells["A5"].PutValue("Delta");
                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);
                cells["B5"].PutValue(40);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series (Y values)
                chart.NSeries.Add("B2:B5", true);

                // Set the category (X) axis data for the whole NSeries collection
                chart.NSeries.CategoryData = "A2:A5";

                // Disable default value labels – we will use custom text instead
                chart.NSeries[0].DataLabels.ShowValue = false;

                // Assign custom text to each data point
                ChartPointCollection points = chart.NSeries[0].Points;
                for (int i = 0; i < points.Count; i++)
                {
                    ChartPoint point = points[i];
                    point.DataLabels.Text = $"Custom {i + 1}";
                    point.DataLabels.Position = LabelPositionType.OutsideEnd;
                    point.DataLabels.Font.Color = Color.DarkBlue;
                    point.DataLabels.Font.IsBold = true;
                    point.DataLabels.Font.Size = 10;
                }

                // Save the workbook
                string outputPath = "DataPointCustomLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
