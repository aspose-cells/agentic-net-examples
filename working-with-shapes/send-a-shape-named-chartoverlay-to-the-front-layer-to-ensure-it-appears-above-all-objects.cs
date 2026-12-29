using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Charts;

namespace AsposeCellsShapeFrontLayerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Add some sample objects to the worksheet to demonstrate Z‑order
                // ------------------------------------------------------------

                // 1. Add a simple rectangle shape (will be behind the overlay)
                Shape backgroundRect = sheet.Shapes.AddRectangle(2, 0, 2, 0, 200, 100);
                backgroundRect.Name = "BackgroundRect";
                backgroundRect.Fill.FillType = FillType.Solid;
                backgroundRect.Fill.SolidFill.Color = Color.LightGray;
                backgroundRect.HasLine = false; // Hide the rectangle border

                // 2. Add a chart shape (will also be behind the overlay)
                int chartIdx = sheet.Charts.Add(ChartType.Column, 12, 0, 22, 10);
                Chart chart = sheet.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Sample Chart";
                chart.ChartObject.Name = "SampleChart"; // Give the chart a name

                // ------------------------------------------------------------
                // Add the overlay shape that we want to bring to the front
                // ------------------------------------------------------------
                Shape overlayShape = sheet.Shapes.AddRectangle(5, 0, 5, 0, 180, 80);
                overlayShape.Name = "ChartOverlay";
                overlayShape.Fill.FillType = FillType.Solid;
                overlayShape.Fill.SolidFill.Color = Color.FromArgb(128, Color.Yellow); // semi‑transparent
                overlayShape.HasLine = true; // Show the rectangle border
                overlayShape.Line.Weight = 2;

                // ------------------------------------------------------------
                // Bring the overlay shape to the front layer
                // ------------------------------------------------------------
                Shape shapeToFront = sheet.Shapes["ChartOverlay"];
                if (shapeToFront != null)
                {
                    // Positive value moves the shape forward; using a large number ensures it is on top
                    shapeToFront.ToFrontOrBack(100);
                    Console.WriteLine("Shape 'ChartOverlay' has been moved to the front layer.");
                }
                else
                {
                    Console.WriteLine("Shape 'ChartOverlay' not found.");
                }

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outFile = "ShapeFrontLayerDemo.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}