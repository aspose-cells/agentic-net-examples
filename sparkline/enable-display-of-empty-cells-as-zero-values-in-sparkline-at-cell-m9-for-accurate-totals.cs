// Title: How to display empty cells as zeros in a line sparkline placed in cell M9 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set sparkline empty cells to zero in worksheet | C# line sparkline plot blanks as zero values with Aspose.Cells | Configure PlotEmptyCellsType.Zero for sparkline in Aspose.Cells .NET | Create sparkline in cell M9 that treats empty cells as zero using Aspose.Cells | Aspose.Cells sparkline blank handling example C#
// Tags: Aspose.Cells sparkline PlotEmptyCellsType zero | line sparkline empty cell handling Aspose.Cells | sparkline destination cell M9 Aspose.Cells | Aspose.Cells workbook save with sparkline | C# Aspose.Cells sparkline configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a new workbook, fills column A with numbers and intentional blanks, adds a line sparkline group sourced from A1:A8 to cell M9, sets PlotEmptyCellsType to Zero so empty cells are plotted as zero, disables point markers for a cleaner look, and saves the workbook as SparklineZeroEmptyCells.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate data in column A (A1:A8) with numbers and intentional blanks
            // Use double.NaN to represent a blank cell (will be left empty)
            double[] data = { 10, 0, 5, double.NaN, 8, 0, double.NaN, 12 };
            for (int i = 0; i < data.Length; i++)
            {
                if (!double.IsNaN(data[i]))
                {
                    cells[i, 0].PutValue(data[i]); // Column A (index 0)
                }
                // else leave the cell empty to simulate an empty cell
            }

            // Add a sparkline group:
            //   - Type code 0 = Line sparkline
            //   - Data range "A1:A8"
            //   - No vertical axis (false)
            //   - Destination cell M9 (row index 8, column index 12)
            int groupIndex = worksheet.SparklineGroups.Add(
                0,                     // Line sparkline type
                "A1:A8",               // Source data range
                false,                 // No vertical axis
                CellArea.CreateCellArea("M9", "M9") // Destination cell
            );

            // Retrieve the created SparklineGroup
            SparklineGroup sparklineGroup = worksheet.SparklineGroups[groupIndex];

            // Configure the group to plot empty cells as zero values
            sparklineGroup.PlotEmptyCellsType = PlotEmptyCellsType.Zero;

            // Optional: hide point markers for a cleaner look
            sparklineGroup.ShowFirstPoint = false;
            sparklineGroup.ShowHighPoint = false;
            sparklineGroup.ShowLowPoint = false;
            sparklineGroup.ShowLastPoint = false;

            // Save the workbook to a file
            string outputPath = "SparklineZeroEmptyCells.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
