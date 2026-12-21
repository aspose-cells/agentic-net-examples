// Title: How to highlight high‑value points in a line sparkline with red markers in cell H3 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set red high point marker for a line sparkline in a specific cell | C# example to enable ShowHighPoint and change marker color for sparkline in H3 | How to customize high point color of a sparkline using Aspose.Cells .NET API | Add line sparkline to cell H3 and highlight maximum values in red with Aspose.Cells | Set high point marker color for sparkline group in Aspose.Cells workbook
// Tags: Aspose.Cells line sparkline high point visual customization | Configure sparkline high point visual style | ShowHighPoint property usage Aspose.Cells | CellsColor object for sparkline high point | Insert sparkline into cell H3 with Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineHighPointDemo
{
    // The example creates a workbook, writes sample data to A3:D3, adds a line sparkline in cell H3, enables the ShowHighPoint option, creates a CellsColor set to System.Drawing.Color.Red, assigns it to the group's HighPointColor to highlight high points in red, optionally adjusts line weight, and saves the file as SparklineHighPointDemo.xlsx.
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

                // Populate sample data that the sparkline will use (row 3 -> index 2)
                // Example data in cells A3:D3
                sheet.Cells["A3"].PutValue(5);
                sheet.Cells["B3"].PutValue(12);
                sheet.Cells["C3"].PutValue(8);
                sheet.Cells["D3"].PutValue(15);

                // Define the location where the sparkline will be placed (cell H3)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 2,   // Row 3 (zero‑based)
                    EndRow = 2,
                    StartColumn = 7, // Column H (zero‑based)
                    EndColumn = 7
                };

                // Add a line sparkline group that references the data range A3:D3
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,          // Type of sparkline
                    "A3:D3",                     // Data range
                    false,                       // isVertical = false (data in rows)
                    sparklineLocation);          // Where the sparkline will appear

                // Retrieve the created sparkline group
                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Enable the display of high points
                group.ShowHighPoint = true;

                // Set the high point marker color to red
                // Create a CellsColor instance and assign the desired .NET Color
                CellsColor highPointColor = workbook.CreateCellsColor();
                highPointColor.Color = Color.Red;
                group.HighPointColor = highPointColor;

                // (Optional) You can also customize other aspects, e.g., line weight
                group.LineWeight = 1.0;

                // Save the workbook to a file
                string outputPath = "SparklineHighPointDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Sparkline placed in cell H3 with high points highlighted in red.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
