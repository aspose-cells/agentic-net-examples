// Title: Enhancing the visual depth of a column sparkline with Aspose.Cells for .NET (C#)
// Common Searches: c# aspose.cells increase column sparkline 3d depth | how to improve visual depth of sparkline in Aspose.Cells .NET | aspnet sparkline group depth property not available workaround | customize column sparkline appearance using Aspose.Cells C# | set sparkline series color and line weight Aspose.Cells
// Tags: Aspose.Cells column sparkline visual depth adjustment | C# sparkline group series color customization | Aspose.Cells sparkline line weight setting | enhance sparkline appearance Aspose.Cells .NET | create workbook with sparkline using Aspose.Cells C#

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a new workbook, fills a 5x5 data range, adds a column sparkline group for A1:E5 placed in column F, notes that the Depth property is unavailable, then customizes the sparkline by setting a light‑blue series color, enabling first/last point markers, adjusting line weight, and finally saves the file as SparklineDepthDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data (5x5 matrix)
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    sheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                }
            }

            // Define the destination area for the sparkline (column F, rows 1‑5)
            CellArea sparklineArea = new CellArea
            {
                StartRow = 0,
                EndRow = 4,
                StartColumn = 5,
                EndColumn = 5
            };

            // Add a column sparkline group
            int groupIndex = sheet.SparklineGroups.Add(
                SparklineType.Column,   // column sparkline (supports 3‑D)
                "A1:E5",                // source data range
                false,                  // plot right‑to‑left
                sparklineArea);         // destination area

            // Retrieve the created group
            SparklineGroup group = sheet.SparklineGroups[groupIndex];

            // NOTE: The Depth property is not available in the current API version.
            // If needed, adjust other visual settings to enhance appearance.

            // Set series color (light blue) using a proper CellsColor instance
            CellsColor seriesColor = workbook.CreateCellsColor();
            seriesColor.Color = Color.LightBlue;
            group.SeriesColor = seriesColor;

            // Optional visual tweaks
            group.ShowFirstPoint = true;
            group.ShowLastPoint = true;
            group.LineWeight = 1.0;

            // Save the workbook
            string outputPath = "SparklineDepthDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
