// Title: How to delete the second sparkline in a SparklineGroup using SparklineCollection.RemoveAt with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove a specific sparkline from a sparkline group | Delete the second sparkline in a line sparkline group using RemoveAt | Aspose.Cells SparklineCollection.RemoveAt example for .xlsx files | Programmatically remove a sparkline by index in an Excel worksheet with Aspose.Cells | How to delete a sparkline placed in column F using Aspose.Cells C#
// Tags: Aspose.Cells SparklineCollection.RemoveAt usage | sparkline removal by index C# | manipulating SparklineGroup in .xlsx workbook | line sparkline group operations Aspose.Cells | delete specific sparkline worksheet C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DeleteSecondSparklineDemo
{
    // The sample creates a new workbook, fills a 3x5 data range, adds a line‑type SparklineGroup in column F, inserts three sparklines (one per row), removes the second sparkline with SparklineGroup.Sparklines.RemoveAt(1), and saves the file as DeleteSecondSparkline.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data (3 rows, 5 columns)
                for (int row = 0; row < 3; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        worksheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // Define the area where sparklines will be placed (column F)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 2,      // three sparklines, one per row
                    StartColumn = 5, // column F (0‑based index)
                    EndColumn = 5
                };

                // Add a sparkline group of type Line
                int groupIndex = worksheet.SparklineGroups.Add(
                    SparklineType.Line,   // sparkline type
                    "A1:E1",              // data range for the first sparkline (will be overridden per row)
                    false,                // ignore hidden cells
                    sparklineLocation);   // where the sparklines will appear

                // Retrieve the created group
                SparklineGroup sparklineGroup = worksheet.SparklineGroups[groupIndex];

                // Add three sparklines – one for each row (A1:E1, A2:E2, A3:E3)
                sparklineGroup.Sparklines.Add(worksheet.Name + "!A1:E1", 0, 5); // Row 0, Column F
                sparklineGroup.Sparklines.Add(worksheet.Name + "!A2:E2", 1, 5); // Row 1, Column F
                sparklineGroup.Sparklines.Add(worksheet.Name + "!A3:E3", 2, 5); // Row 2, Column F

                Console.WriteLine($"Initial sparkline count: {sparklineGroup.Sparklines.Count}");

                // Delete the second sparkline (zero‑based index 1) using SparklineCollection.RemoveAt
                sparklineGroup.Sparklines.RemoveAt(1);

                Console.WriteLine($"Sparkline count after removal: {sparklineGroup.Sparklines.Count}");

                // Save the workbook
                string outputPath = "DeleteSecondSparkline.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
