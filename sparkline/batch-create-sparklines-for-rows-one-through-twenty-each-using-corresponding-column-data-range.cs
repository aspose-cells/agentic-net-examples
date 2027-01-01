// Title: Create line sparklines for rows 1‑20 using individual A:D source ranges in a C# Aspose.Cells workbook
// Common Searches: how to add a line sparkline for each row in an Aspose.Cells C# workbook | batch generate sparklines from A to D columns for rows 1 to 20 using Aspose.Cells | Aspose.Cells C# example for setting different sparkline source ranges per row | customize high and low point colors of sparklines in Aspose.Cells C# | save an Excel file with sparklines created by Aspose.Cells in C#
// Tags: add line sparklines per row Aspose.Cells C# | sparkline group custom high low colors Aspose.Cells | batch sparkline source range generation Aspose.Cells | save workbook with sparklines Aspose.Cells Xlsx | populate sample data columns A-D Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

// The example creates a new workbook, fills columns A‑D with sample data for rows 1‑20, defines a sparkline location in column F, adds a line sparkline group with a placeholder range, customizes high/low point colors and line weight, then iterates over each row to add a sparkline whose source range matches that row's A:D cells, and finally saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data in columns A (0) to D (3) for rows 1‑20
            for (int row = 0; row < 20; row++)
            {
                for (int col = 0; col < 4; col++)
                {
                    // Example data: (row index + 1) * (column index + 1)
                    sheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                }
            }

            // Define the area where the sparklines will be placed (column F, rows 1‑20)
            CellArea sparklineLocation = new CellArea
            {
                StartRow = 0,   // Row 1 (zero‑based)
                EndRow = 19,    // Row 20
                StartColumn = 5, // Column F (zero‑based)
                EndColumn = 5
            };

            // Add a sparkline group. Provide a dummy data range (first row) because the API
            // requires a non‑empty range; each sparkline will later use its own source range.
            int groupIndex = sheet.SparklineGroups.Add(
                SparklineType.Line,
                "A1:D1",          // dummy range
                false,
                sparklineLocation);

            SparklineGroup group = sheet.SparklineGroups[groupIndex];

            // Optional: customize the appearance of the sparkline group
            group.ShowHighPoint = true;
            group.ShowLowPoint = true;
            group.HighPointColor.Color = Color.Green;
            group.LowPointColor.Color = Color.Red;
            group.LineWeight = 1.0;
            group.SeriesColor = workbook.CreateCellsColor();
            group.SeriesColor.Color = Color.Blue;

            // Add a sparkline for each row (1‑20) using the corresponding row's data range A:D
            for (int row = 0; row < 20; row++)
            {
                string dataRange = $"A{row + 1}:D{row + 1}";
                group.Sparklines.Add(dataRange, row, 5); // column 5 = F
            }

            // Save the workbook with the sparklines
            string outputPath = "SparklinesBatch.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
