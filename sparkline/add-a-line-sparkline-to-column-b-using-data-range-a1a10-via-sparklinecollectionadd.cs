// Title: Create a line sparkline in column B from range A1:A10 using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add line sparkline to column B using SparklineCollection.Add | How to generate a line sparkline from A1:A10 and place it in B1 with Aspose.Cells | Aspose.Cells SparklineGroup line type example for .NET | Set high, low, first, last markers on a line sparkline in C# | Save workbook with sparkline to XLSX using Aspose.Cells
// Tags: Aspose.Cells line sparkline creation | SparklineCollection.Add method usage | SparklineGroup data range A1:A10 | place sparkline in column B C# | configure sparkline markers Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineDemo
{
    // The example creates a new workbook, fills cells A1‑A10 with numeric data, defines B1 as the sparkline location, adds a line SparklineGroup for the range A1:A10, inserts the sparkline into column B using SparklineCollection.Add, enables high/low/first/last point markers, and saves the file as LineSparklineInColumnB.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data in column A (A1:A10)
                for (int i = 0; i < 10; i++)
                {
                    // Put some numeric values; you can replace with any data you need
                    worksheet.Cells[i, 0].PutValue(i + 1);
                }

                // Define the location where the sparkline will be placed (column B, row 1 -> B1)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 1,
                    EndColumn = 1
                };

                // Add a new SparklineGroup of type Line.
                // The data range is also A1:A10 (the same range we filled above).
                int groupIndex = worksheet.SparklineGroups.Add(
                    SparklineType.Line,   // Line sparkline
                    "A1:A10",             // Data range for the sparkline group
                    false,                // No need to plot empty cells as zero
                    sparklineLocation);   // Location of the first sparkline (B1)

                // Retrieve the created SparklineGroup
                SparklineGroup sparklineGroup = worksheet.SparklineGroups[groupIndex];

                // Add a sparkline to the group using SparklineCollection.Add.
                // Parameters: data range, row index, column index where the sparkline will appear.
                // Here we add it to B1 (row 0, column 1).
                sparklineGroup.Sparklines.Add("A1:A10", 0, 1);

                // Optional: set some visual properties for the sparkline group
                sparklineGroup.ShowHighPoint = true;
                sparklineGroup.ShowLowPoint = true;
                sparklineGroup.ShowFirstPoint = true;
                sparklineGroup.ShowLastPoint = true;

                // Save the workbook to a file
                string outputPath = "LineSparklineInColumnB.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("A line sparkline has been added to column B using data range A1:A10.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
