// Title: Add a Win/Loss sparkline to cell E2 from range F2:F12 using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells create win loss sparkline in a specific cell | How to add a win/loss sparkline to E2 referencing F2:F12 with Aspose.Cells | Aspose.Cells example for creating a win‑loss sparkline group | Generate a win‑loss sparkline in an XLSX file using Aspose.Cells .NET | Programmatically set sparkline location and data range in Aspose.Cells C#
// Tags: Aspose.Cells win loss sparkline creation | C# sparkline group API Aspose | populate sparkline data range F2:F12 | place sparkline in cell E2 Aspose.Cells | save workbook as XLSX with sparkline

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WinLossSparklineDemo
{
    // The sample creates a new workbook, fills cells F2‑F12 with numeric values, defines cell E2 as the sparkline location, adds a Win/Loss sparkline group referencing the F2:F12 range, inserts the sparkline into E2, and saves the file as WinLossSparkline.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data in the range F2:F12 (column index 5, rows 1‑11)
                // You can replace these values with your own data source if needed
                double[] sampleData = { 5, -3, 2, -1, 0, 4, -2, 3, -4, 1, -5 };
                for (int i = 0; i < sampleData.Length; i++)
                {
                    // Row index is i + 1 because data starts at row 2 (zero‑based index)
                    sheet.Cells[i + 1, 5].PutValue(sampleData[i]);
                }

                // Define the cell area where the sparkline will be placed (E2)
                // Column E -> index 4, Row 2 -> index 1 (zero‑based)
                CellArea sparklineLocation = new CellArea
                {
                    StartColumn = 4,
                    EndColumn = 4,
                    StartRow = 1,
                    EndRow = 1
                };

                // Add a Win/Loss sparkline group.
                // Parameters: type, data range, isVertical (false for horizontal), location area
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.WinLoss,
                    "F2:F12",
                    false,
                    sparklineLocation);

                // Retrieve the created group (optional, useful if you want to customize it)
                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Add the sparkline to the group.
                // Parameters: data range, row index, column index of the sparkline cell
                group.Sparklines.Add("F2:F12", 1, 4);

                // (Optional) Customize appearance – e.g., set series color
                // CellsColor seriesColor = workbook.CreateCellsColor();
                // seriesColor.Color = System.Drawing.Color.DarkBlue;
                // group.SeriesColor = seriesColor;

                // Save the workbook
                string outputPath = "WinLossSparkline.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the sparkline:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
