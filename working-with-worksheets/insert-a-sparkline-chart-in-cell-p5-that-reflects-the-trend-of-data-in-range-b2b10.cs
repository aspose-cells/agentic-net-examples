using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data in B2:B10 (zero‑based indices: column 1, rows 1‑9)
                for (int i = 1; i <= 9; i++)
                {
                    // Example values: 10, 20, 15, 30, 25, 40, 35, 50, 45
                    int value = 10 * i;
                    sheet.Cells[i, 1].PutValue(value);
                }

                // Define the location where the sparkline will be placed: cell P5
                // Column P = 15 (A=0), Row 5 = index 4
                CellArea sparklineLocation = CellArea.CreateCellArea("P5", "P5");

                // Add a sparkline group of type Line.
                // Parameters: SparklineType, data range, isVertical (false for rows), location area
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "B2:B10",
                    false,
                    sparklineLocation);

                // Retrieve the created group (optional customization)
                SparklineGroup group = sheet.SparklineGroups[groupIndex];
                // Example customizations (feel free to adjust or remove)
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;
                group.HighPointColor.Color = System.Drawing.Color.Green;
                group.LowPointColor.Color = System.Drawing.Color.Red;
                group.LineWeight = 1.0;

                // Save the workbook
                string outputPath = "SparklineExample.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the sparkline:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}