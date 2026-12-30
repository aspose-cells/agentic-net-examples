using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartCloneExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare source worksheet with sample data
                // -------------------------------------------------
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "SourceData";

                // Sample data for the source chart
                srcSheet.Cells["A1"].PutValue("Category");
                srcSheet.Cells["A2"].PutValue("A");
                srcSheet.Cells["A3"].PutValue("B");
                srcSheet.Cells["A4"].PutValue("C");

                srcSheet.Cells["B1"].PutValue("Value");
                srcSheet.Cells["B2"].PutValue(10);
                srcSheet.Cells["B3"].PutValue(20);
                srcSheet.Cells["B4"].PutValue(30);

                // -------------------------------------------------
                // 2. Add a chart to the source worksheet
                // -------------------------------------------------
                int srcChartIdx = srcSheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart srcChart = srcSheet.Charts[srcChartIdx];

                // Set data range for the source chart
                srcChart.NSeries.Add("B2:B4", true);
                srcChart.NSeries.CategoryData = "A2:A4";

                // Optional: give the chart a name
                srcChart.Name = "SourceChart";

                // -------------------------------------------------
                // 3. Clone the chart shape to a new worksheet
                // -------------------------------------------------
                // Create a destination worksheet
                Worksheet destSheet = workbook.Worksheets.Add("ClonedChartSheet");

                // Add some different data to the destination sheet (will be used later)
                destSheet.Cells["A1"].PutValue("Category");
                destSheet.Cells["A2"].PutValue("X");
                destSheet.Cells["A3"].PutValue("Y");
                destSheet.Cells["A4"].PutValue("Z");

                destSheet.Cells["B1"].PutValue("Value");
                destSheet.Cells["B2"].PutValue(40);
                destSheet.Cells["B3"].PutValue(50);
                destSheet.Cells["B4"].PutValue(60);

                // Get the ChartShape that represents the source chart
                ChartShape srcChartShape = srcChart.ChartObject;

                // Clone the chart shape onto the destination sheet using the same position
                ChartShape clonedChartShape = destSheet.Shapes.AddCopy(
                    srcChartShape,
                    srcChartShape.UpperLeftRow,
                    srcChartShape.Top,
                    srcChartShape.UpperLeftColumn,
                    srcChartShape.Left) as ChartShape;

                if (clonedChartShape == null)
                {
                    Console.WriteLine("Failed to clone the chart shape.");
                    return;
                }

                // Preserve the original size
                clonedChartShape.Height = srcChartShape.Height;
                clonedChartShape.Width = srcChartShape.Width;

                // -------------------------------------------------
                // 4. Retrieve the newly created chart object on the destination sheet
                // -------------------------------------------------
                // After AddCopy, a new Chart is automatically added to the destination sheet's Charts collection.
                // The newly added chart will be the last one in the collection.
                int destChartIdx = destSheet.Charts.Count - 1;
                Chart destChart = destSheet.Charts[destChartIdx];

                // -------------------------------------------------
                // 5. Modify the data series of the cloned chart
                // -------------------------------------------------
                // Clear existing series (optional, but ensures we start fresh)
                destChart.NSeries.Clear();

                // Add a new series that points to the data on the destination sheet
                destChart.NSeries.Add("B2:B4", true);
                destChart.NSeries.CategoryData = "A2:A4";

                // Change the chart type to a different one (e.g., Bar)
                destChart.Type = ChartType.Bar;

                // Update some visual properties
                destChart.Title.Text = "Cloned Chart with New Data";
                destChart.ShowLegend = true;
                destChart.Legend.Position = LegendPositionType.Bottom;

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                string outFile = "ClonedChartResult.xlsx";

                // Ensure the directory exists (if a path is provided)
                string outDir = Path.GetDirectoryName(outFile);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}