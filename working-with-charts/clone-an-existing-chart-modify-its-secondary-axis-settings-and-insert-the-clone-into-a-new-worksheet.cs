using System;
using System.Drawing;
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
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceData";

                // Populate sample data for the chart
                sourceSheet.Cells["A1"].PutValue("Category");
                sourceSheet.Cells["A2"].PutValue("A");
                sourceSheet.Cells["A3"].PutValue("B");
                sourceSheet.Cells["A4"].PutValue("C");

                sourceSheet.Cells["B1"].PutValue("Series 1");
                sourceSheet.Cells["B2"].PutValue(100);
                sourceSheet.Cells["B3"].PutValue(200);
                sourceSheet.Cells["B4"].PutValue(300);

                sourceSheet.Cells["C1"].PutValue("Series 2");
                sourceSheet.Cells["C2"].PutValue(5000);
                sourceSheet.Cells["C3"].PutValue(3000);
                sourceSheet.Cells["C4"].PutValue(1000);

                // Add a chart to the source worksheet
                int chartIndex = sourceSheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart originalChart = sourceSheet.Charts[chartIndex];

                // Set the data range for the chart
                originalChart.NSeries.Add("B2:B4", true);
                originalChart.NSeries.Add("C2:C4", true);
                originalChart.NSeries.CategoryData = "A2:A4";

                // Enable secondary axis for the second series
                originalChart.NSeries[1].PlotOnSecondAxis = true;

                // -----------------------------------------------------------------
                // Insert a cloned chart into a new worksheet and modify its secondary axis
                // -----------------------------------------------------------------
                Worksheet targetSheet = workbook.Worksheets.Add("ClonedChartSheet");

                // Create a new chart on the target sheet with the same type as the original
                int clonedChartIndex = targetSheet.Charts.Add(originalChart.Type, 5, 0, 20, 8);
                Chart clonedChart = targetSheet.Charts[clonedChartIndex];

                // Manually copy series definitions from the original chart
                foreach (Series srcSeries in originalChart.NSeries)
                {
                    // Use the source series' values range; orientation is vertical for column charts
                    clonedChart.NSeries.Add(srcSeries.Values, true);
                }

                // Copy category data range
                clonedChart.NSeries.CategoryData = originalChart.NSeries.CategoryData;

                // Ensure the second series is plotted on the secondary axis
                if (clonedChart.NSeries.Count > 1)
                {
                    clonedChart.NSeries[1].PlotOnSecondAxis = true;
                }

                // Modify secondary value axis settings
                Axis secondaryValueAxis = clonedChart.SecondValueAxis;
                secondaryValueAxis.Title.Text = "Secondary Axis (Cloned)";
                secondaryValueAxis.IsVisible = true;
                secondaryValueAxis.MinValue = 0;
                secondaryValueAxis.MaxValue = 6000;
                secondaryValueAxis.MajorUnit = 1000;
                secondaryValueAxis.MinorUnit = 200;
                secondaryValueAxis.Title.Font.Size = 12;
                secondaryValueAxis.Title.Font.Color = Color.DarkBlue;

                // Optionally modify secondary category axis
                Axis secondaryCategoryAxis = clonedChart.SecondCategoryAxis;
                secondaryCategoryAxis.IsVisible = true;
                secondaryCategoryAxis.Title.Text = "Secondary Category Axis (Cloned)";
                secondaryCategoryAxis.Title.Font.Size = 11;
                secondaryCategoryAxis.Title.Font.Color = Color.DarkGreen;

                // Position the cloned chart (optional adjustments)
                clonedChart.ChartObject.X = 50;
                clonedChart.ChartObject.Y = 50;
                clonedChart.ChartObject.Width = 500;
                clonedChart.ChartObject.Height = 350;

                // -----------------------------------------------------------------
                // Save the workbook to verify the result
                // -----------------------------------------------------------------
                string outputPath = "ChartCloneResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Original chart is on sheet 'SourceData'.");
                Console.WriteLine("Cloned and modified chart is on sheet 'ClonedChartSheet'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}