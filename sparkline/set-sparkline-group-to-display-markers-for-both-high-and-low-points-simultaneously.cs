// Title: How to enable and color high‑ and low‑point markers in a line sparkline group using Aspose.Cells for .NET
// Common Searches: asp.net sparkline show high point and low point markers together | c# set highpoint and lowpoint colors for line sparkline in Aspose.Cells | add line sparkline group with both high and low markers in Excel via Aspose.Cells | configure sparkline markers for high and low values in a .NET workbook | Aspose.Cells example displaying high low markers in sparkline group
// Tags: line sparkline group high low markers Aspose.Cells | set sparkline highpoint lowpoint colors .NET | configure sparkline markers Excel workbook C# | Aspose.Cells sparkline group customization | save workbook with sparkline xlsx Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineHighLowMarkersDemo
{
    // The sample creates a new workbook, fills a 4x5 data range, adds a line sparkline group covering A1:E4 placed in column F, enables both high‑ and low‑point markers, applies custom colors to those markers and the series line, sets the line weight, and saves the file as SparklineHighLowMarkers.xlsx.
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

                // Populate sample data for the sparkline (4 rows, 5 columns)
                // Each row will have its own sparkline
                for (int row = 0; row < 4; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        // Simple varying data: (row+1)*(col+1) + random offset
                        sheet.Cells[row, col].PutValue((row + 1) * (col + 1) + (row * 2));
                    }
                }

                // Define the destination area where sparklines will be placed (column F)
                CellArea destination = new CellArea
                {
                    StartRow = 0,
                    EndRow = 3,
                    StartColumn = 5, // Column F (0‑based index)
                    EndColumn = 5
                };

                // Add a line sparkline group covering the data range A1:E4
                // Parameters: SparklineType, dataRange, isVertical, destination area
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "A1:E4",
                    false,
                    destination);

                // Retrieve the created sparkline group
                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Enable markers for both high and low points
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;

                // Optional: set distinct colors for the high and low markers
                group.HighPointColor = workbook.CreateCellsColor();
                group.HighPointColor.Color = Color.Green;

                group.LowPointColor = workbook.CreateCellsColor();
                group.LowPointColor.Color = Color.Red;

                // Optional: set the line color and weight for better visibility
                group.SeriesColor = workbook.CreateCellsColor();
                group.SeriesColor.Color = Color.Blue;
                group.LineWeight = 1.0;

                // Save the workbook to a file
                string outputPath = "SparklineHighLowMarkers.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Sparkline group displays markers for both high and low points.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the sparkline workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
