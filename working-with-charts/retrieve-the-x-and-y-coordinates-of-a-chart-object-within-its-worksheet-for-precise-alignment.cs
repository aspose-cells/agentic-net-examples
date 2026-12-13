// Title: How to read and modify a chart’s X/Y coordinates to align it with a specific cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get chart object X and Y position in points | Aspose.Cells move chart to cell C5 programmatically | Retrieve chart coordinates and align chart to worksheet cell with Aspose.Cells | Set chart top‑left corner to a specific cell using Aspose.Cells .NET | Calculate point offset for chart placement in Excel with Aspose.Cells
// Tags: chart object position adjustment Aspose.Cells | chart coordinates points retrieval Aspose.Cells | align chart to cell C5 Aspose.Cells | worksheet cell offset calculation points C# | programmatic chart placement Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example loads or creates an Excel workbook, reads the first chart’s X, Y, Width, and Height values (in points) via its ChartObject, computes the point offsets for column C and row 5, updates the chart’s X and Y to align the top‑left corner with cell C5, and saves the workbook with the new chart placement.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the workbook that contains the chart.
            string inputPath = "ChartSample.xlsx";
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                ws.Cells["A1"].PutValue("Category");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["A3"].PutValue("B");
                ws.Cells["A4"].PutValue("C");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["B3"].PutValue(20);
                ws.Cells["B4"].PutValue(30);

                // Add a column chart.
                int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Initial position (points).
                chart.ChartObject.X = 120;
                chart.ChartObject.Y = 250;
                chart.ChartObject.Width = 400;
                chart.ChartObject.Height = 300;

                try
                {
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            Worksheet worksheet = workbook.Worksheets[0];

            if (worksheet.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the worksheet.");
                return;
            }

            // Retrieve the first chart.
            Chart firstChart = worksheet.Charts[0];
            ChartShape chartShape = firstChart.ChartObject;

            // Current coordinates (points).
            Console.WriteLine($"Chart \"{firstChart.Name}\" coordinates (in points):");
            Console.WriteLine($"  X      = {chartShape.X}");
            Console.WriteLine($"  Y      = {chartShape.Y}");
            Console.WriteLine($"  Width  = {chartShape.Width}");
            Console.WriteLine($"  Height = {chartShape.Height}");

            // ------------------------------------------------------------
            // Align the chart's top‑left corner to cell C5 (row 4, column 2).
            // ------------------------------------------------------------
            int targetRow = 4;      // Zero‑based index for row 5 (C5).
            int targetColumn = 2;   // Zero‑based index for column C.

            // Approximate conversion:
            //   - Column width (characters) → points (approx 7 points per character).
            //   - Row height is already in points.
            double columnWidthChars = worksheet.Cells.GetColumnWidth(targetColumn);
            double columnOffsetPoints = columnWidthChars * 7.0; // rough conversion

            // Accumulate row heights up to the target row to get the Y offset.
            double rowOffsetPoints = 0;
            for (int r = 0; r < targetRow; r++)
            {
                rowOffsetPoints += worksheet.Cells.GetRowHeight(r);
            }

            // Set new position (cast to int if the API expects integer values).
            chartShape.X = (int)columnOffsetPoints;
            chartShape.Y = (int)rowOffsetPoints;

            Console.WriteLine("Chart moved so its top‑left aligns with cell C5:");
            Console.WriteLine($"  New X = {chartShape.X}");
            Console.WriteLine($"  New Y = {chartShape.Y}");

            // Save the workbook with the updated chart position.
            string outputPath = "ChartAligned.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with aligned chart at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save aligned workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
