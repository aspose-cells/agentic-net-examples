// Title: Generate a multi‑series line sparkline from multiple ranges using Aspose.Cells for .NET (C#)
// Common Searches: how to create a multi‑series sparkline in Aspose.Cells C# | Aspose.Cells add sparkline group with two data ranges | C# code for line sparkline with separate source ranges in Excel | set custom colors for high and low points in Aspose.Cells sparkline | ignore hidden cells when creating a sparkline group with Aspose.Cells | save workbook containing multi‑series sparkline using Aspose.Cells .NET
// Tags: multi-series sparkline group Aspose.Cells | line sparkline multiple data ranges C# | sparkline series color customization .NET | high low point markers Aspose.Cells sparkline | sparkline group ignore hidden cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace SparklineMultiSeriesDemo
{
    // The example creates a new workbook, populates two 4×4 data blocks (A1:D4 and A6:D9), adds a line sparkline group that references both ranges as a comma‑separated multi‑series source, configures high/low/first/last point markers and custom series, high‑point, and low‑point colors, and saves the file as 'MultiSeriesSparkline.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // Populate first data series (rows 1‑4, columns A‑D)
                // ------------------------------------------------------------
                for (int row = 0; row < 4; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        // Simple arithmetic series: (row+1)*(col+1)
                        cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // ------------------------------------------------------------
                // Populate second data series (rows 6‑9, columns A‑D)
                // ------------------------------------------------------------
                for (int row = 5; row < 9; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        // Different pattern to distinguish the series
                        cells[row, col].PutValue((row - 4) * (col + 2));
                    }
                }

                // Define the location where the sparkline(s) will be displayed (column F, rows 1‑4)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 3,
                    StartColumn = 5,
                    EndColumn = 5
                };

                // Add a sparkline group with a multi‑series data range.
                // Multiple ranges are separated by commas.
                string multiSeriesRange = "A1:D4,A6:D9";
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,   // type of sparkline
                    multiSeriesRange,     // combined data ranges
                    false,                // ignore hidden cells
                    sparklineLocation);   // where the sparkline will appear

                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Optional: customize appearance
                sparklineGroup.ShowHighPoint = true;
                sparklineGroup.ShowLowPoint = true;
                sparklineGroup.ShowFirstPoint = true;
                sparklineGroup.ShowLastPoint = true;

                // Set colors for the series and markers
                CellsColor seriesColor = workbook.CreateCellsColor();
                seriesColor.Color = Color.DarkBlue;
                sparklineGroup.SeriesColor = seriesColor;

                CellsColor highPointColor = workbook.CreateCellsColor();
                highPointColor.Color = Color.Green;
                sparklineGroup.HighPointColor = highPointColor;

                CellsColor lowPointColor = workbook.CreateCellsColor();
                lowPointColor.Color = Color.Red;
                sparklineGroup.LowPointColor = lowPointColor;

                // Save the workbook
                string outputPath = "MultiSeriesSparkline.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the multi‑series sparkline:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
