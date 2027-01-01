// Title: Rotate primary Y‑axis tick labels 90 degrees clockwise in an Aspose.Cells chart using C#
// Common Searches: C# Aspose.Cells rotate Y axis tick labels 90 degrees | set TickLabels.RotationAngle for primary value axis in Aspose.Cells chart | disable automatic tick label rotation Aspose.Cells .NET | how to change orientation of Y‑axis labels in Aspose.Cells column chart | Aspose.Cells chart axis label formatting C# example
// Tags: primary Y axis tick label rotation Aspose.Cells | TickLabels.RotationAngle property C# | disable automatic tick label rotation Aspose.Cells | chart axis label orientation .NET | column chart formatting Aspose.Cells | Aspose.Cells rotate axis labels example

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TickLabelsRotationDemo
{
    // The sample creates a workbook, adds a column chart, accesses the primary Y (value) axis TickLabels, disables automatic rotation, sets the RotationAngle to 90 degrees clockwise, and saves the file as TickLabelsRotated.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["A4"].PutValue("C");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Access the primary Y axis (value axis)
                Axis primaryYAxis = chart.ValueAxis;

                // Access the TickLabels object of the primary Y axis
                TickLabels tickLabels = primaryYAxis.TickLabels;

                // Rotate the tick labels 90 degrees clockwise
                tickLabels.IsAutomaticRotation = false; // Disable automatic rotation
                tickLabels.RotationAngle = 90; // 90 degrees clockwise

                // Optional: adjust other visual properties if desired
                // tickLabels.Font.IsBold = true;
                // tickLabels.Font.Color = System.Drawing.Color.Blue;

                // Save the workbook to a file
                string outputPath = "TickLabelsRotated.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Tick labels on the primary Y axis have been rotated 90 degrees clockwise.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
