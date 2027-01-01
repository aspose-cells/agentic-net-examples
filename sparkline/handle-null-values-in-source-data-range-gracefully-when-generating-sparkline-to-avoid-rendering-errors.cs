// Title: Create line sparklines in Aspose.Cells for .NET and skip null cells using PlotEmptyCellsType.NotPlotted
// Common Searches: C# Aspose.Cells how to skip empty cells when creating line sparklines | set PlotEmptyCellsType to NotPlotted for sparklines in .NET | generate Excel sparklines with gaps for null values using Aspose.Cells | avoid sparkline rendering errors caused by blank cells in C# | customize high and low points in Aspose.Cells line sparkline group
// Tags: Aspose.Cells line sparkline null handling | PlotEmptyCellsType NotPlotted example C# | sparkline empty cells gap rendering Aspose | C# generate Excel sparklines with null values | high low point customization Aspose.Cells sparkline

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineNullHandlingDemo
{
    // The example creates a workbook, fills a range with numeric values leaving some cells empty to represent nulls, adds a line sparkline group over that range, sets PlotEmptyCellsType to NotPlotted so empty cells appear as gaps, customizes high/low point markers and line weight, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate source data with some empty (null) cells
                // Row 0: 5, null, 3, 8
                sheet.Cells["A1"].PutValue(5);
                // B1 left empty to represent null
                sheet.Cells["C1"].PutValue(3);
                sheet.Cells["D1"].PutValue(8);

                // Row 1: 2, 7, null, 1
                sheet.Cells["A2"].PutValue(2);
                sheet.Cells["B2"].PutValue(7);
                // C2 left empty
                sheet.Cells["D2"].PutValue(1);

                // Define the area where sparklines will be placed (two rows, one column)
                CellArea sparklineArea = new CellArea
                {
                    StartRow = 0,
                    EndRow = 1,
                    StartColumn = 4, // Column E (0‑based index)
                    EndColumn = 4
                };

                // Add a sparkline group for line sparklines
                // Data range includes possible empty cells, e.g., "A1:D2"
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "A1:D2",
                    false,               // Do not plot right‑to‑left
                    sparklineArea);

                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Set how empty cells are plotted.
                // NotPlotted corresponds to leaving a gap (same as the former PlotEmptyCellsType.Gap)
                group.PlotEmptyCellsType = PlotEmptyCellsType.NotPlotted;

                // Optional visual customizations
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;
                group.HighPointColor.Color = Color.Green;
                group.LowPointColor.Color = Color.Red;
                group.LineWeight = 1.0;

                // Save the workbook
                string outputPath = "SparklineWithNullsHandled.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating sparklines:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
