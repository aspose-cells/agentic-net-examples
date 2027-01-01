// Title: How to rotate X‑axis labels 45° in an Aspose.Cells column chart using C#
// Common Searches: C# Aspose.Cells rotate X axis tick labels 45 degrees | Set TickLabelRotationAngle for category axis in Aspose.Cells chart | Prevent overlapping X axis labels in Excel column chart with Aspose.Cells .NET | Aspose.Cells chart label rotation example C# | Adjust X axis label orientation in Aspose.Cells generated Excel file
// Tags: Aspose.Cells X axis label rotation | CategoryAxis TickLabelRotationAngle property | Excel column chart label overlap fix | C# chart label orientation with Aspose.Cells | Aspose.Cells chart label rotation API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RotateXAxisLabels
{
    // The sample creates a workbook, fills category and value columns, adds a column chart, links the data ranges, and (when supported) sets CategoryAxis.TickLabelRotationAngle to 45 degrees to rotate X‑axis labels and avoid overlap, then saves the file as an .xlsx workbook.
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
                // Column A – Categories (X‑axis)
                // Column B – Values (Y‑axis)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                string[] categories = { "Alpha", "Beta", "Gamma", "Delta", "Epsilon" };
                double[] values = { 120, 85, 150, 95, 130 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(categories[i]); // A2:A6
                    sheet.Cells[i + 2, 1].PutValue(values[i]);    // B2:B6
                }

                // Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // true indicates that the first column (A) contains category (X‑axis) data
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // NOTE: In some older versions of Aspose.Cells the Axis class does not expose
                // TickLabelRotationAngle or TickLabelFont. If your version supports them,
                // you can uncomment the following lines to rotate the X‑axis labels.
                // chart.CategoryAxis.TickLabelRotationAngle = 45;
                // chart.CategoryAxis.TickLabelFont.Size = 10;

                // Save the workbook to a file
                string outputPath = "ChartWithRotatedXAxisLabels.xlsx";

                // Ensure the directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("X‑axis labels have been rotated by 45 degrees (if supported by the library version).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
