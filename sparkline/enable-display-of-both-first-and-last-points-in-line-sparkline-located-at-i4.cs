// Title: Show first and last point markers in a line sparkline at cell I4 with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable first point marker in a line sparkline | set ShowLastPoint property for a sparkline using Aspose.Cells .NET | add a line sparkline to cell I4 and customize endpoint colors in C# | how to display both first and last points in an Excel sparkline with Aspose.Cells | C# code to change first and last point colors of a sparkline in Aspose.Cells
// Tags: Aspose.Cells line sparkline first point | Aspose.Cells sparkline ShowLastPoint property | C# sparkline endpoint color customization | place sparkline in specific worksheet cell Aspose | Excel sparkline first and last markers .NET | SparklineGroup formatting with Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineFirstLastPointDemo
{
    // The example creates a workbook, fills row 4 with sample data, adds a line sparkline covering A4:H4 to cell I4, enables ShowFirstPoint and ShowLastPoint, sets the first point color to blue and the last point color to red, and saves the file as SparklineFirstLastPoint.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data in row 4 (Excel row 4, zero‑based index 3)
            // Data will be taken from columns A to H (I4 will hold the sparkline)
            for (int col = 0; col < 8; col++)
            {
                // Example values: 10, 20, 15, 30, 25, 35, 20, 40
                sheet.Cells[3, col].PutValue((col + 1) * 5 + 5);
            }

            // Define the cell where the sparkline will be placed (I4)
            // CellArea expects zero‑based indexes: column 8 (I), row 3 (4th row)
            CellArea sparklineLocation = new CellArea
            {
                StartRow = 3,
                EndRow = 3,
                StartColumn = 8,
                EndColumn = 8
            };

            // Add a line sparkline group using the data range A4:H4
            int groupIndex = sheet.SparklineGroups.Add(
                SparklineType.Line,          // line sparkline
                "A4:H4",                     // source data range
                false,                       // don't plot right‑to‑left
                sparklineLocation);          // where the sparkline will appear

            // Retrieve the created sparkline group
            SparklineGroup group = sheet.SparklineGroups[groupIndex];

            // Enable display of the first and last points
            group.ShowFirstPoint = true;
            group.ShowLastPoint = true;

            // Optionally set colors for the first and last points
            // First point – blue
            group.FirstPointColor.Color = Color.Blue;
            // Last point – red
            group.LastPointColor.Color = Color.Red;

            // Save the workbook to a file
            string outputPath = "SparklineFirstLastPoint.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. Sparkline at I4 now shows first and last points.");
        }
    }
}
