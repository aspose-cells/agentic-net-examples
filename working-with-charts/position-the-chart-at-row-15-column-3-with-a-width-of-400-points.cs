// Title: Position a chart at row 15, column C and set its width to 400 points using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# place chart at specific row and column | set chart width in points with Aspose.Cells .NET | calculate X Y coordinates for chart placement in Aspose.Cells | move Excel chart to row 15 column C using Aspose.Cells API | adjust chart object size in points in C# Aspose.Cells
// Tags: row column based chart placement Aspose.Cells | ChartObject X Y coordinate configuration Aspose.Cells | chart width configuration points Aspose.Cells | Aspose.Cells chart positioning example C# | Excel chart size adjustment Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartPositionExample
{
    // The sample creates a workbook, adds sample data, inserts a column chart, computes X/Y coordinates in points to locate the chart at row 15 (index 14) and column C (index 2), sets the chart width to 400 points, and saves the result as ChartPositioned.xlsx.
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
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["A4"].PutValue("C");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["B4"].PutValue(30);

                // Add a chart to the worksheet (initial position is temporary)
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 0, 0, 10, 5);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Position the chart at row 15 (index 14) and column 3 (index 2)
                // Aspose.Cells newer versions use X/Y (points) for positioning.
                // Approximate conversion: default column width ≈ 64 points, default row height ≈ 15 points.
                chart.ChartObject.X = 2 * 64;   // Column 3 (zero‑based index 2)
                chart.ChartObject.Y = 14 * 15; // Row 15 (zero‑based index 14)

                // Set the chart width to 400 points (height left as default)
                chart.ChartObject.Width = 400;

                // Save the workbook
                string outputPath = "ChartPositioned.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
