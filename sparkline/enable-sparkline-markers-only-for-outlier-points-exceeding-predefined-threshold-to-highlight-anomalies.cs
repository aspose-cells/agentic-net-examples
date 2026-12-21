// Title: Create Excel sparklines that display red markers only for values above a defined threshold using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# sparkline show markers for values greater than 80 | how to highlight outlier points in Excel sparklines with Aspose.Cells | C# generate sparkline group with red markers for threshold exceedance | Aspose.Cells add second sparkline group to display only outlier markers | create helper range for outlier values and bind to sparkline in .NET | hide sparkline line and show only markers using Aspose.Cells
// Tags: sparkline outlier markers Aspose.Cells | threshold driven sparkline highlighting C# | helper range for outlier sparklines .NET | hide sparkline line show only markers | dual sparkline groups Excel Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineOutlierMarkersDemo
{
    // The example defines an outlier threshold, generates sample data, adds a normal line sparkline group, creates a helper range that copies only values exceeding the threshold, adds a second sparkline group linked to this helper range, enables red markers while hiding the line to highlight outliers, adjusts column widths, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define the outlier threshold
                const double OutlierThreshold = 80.0;

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data (10 rows, 4 numeric columns)
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Val1");
                sheet.Cells["C1"].PutValue("Val2");
                sheet.Cells["D1"].PutValue("Val3");
                sheet.Cells["E1"].PutValue("Val4");

                Random rnd = new Random();
                for (int row = 1; row <= 10; row++)
                {
                    sheet.Cells[row, 0].PutValue($"R{row}");
                    for (int col = 1; col <= 4; col++)
                    {
                        double val = 50 + rnd.NextDouble() * 60; // 50‑110
                        sheet.Cells[row, col].PutValue(Math.Round(val, 2));
                    }
                }

                // -----------------------------------------------------------------
                // 1. Add a normal sparkline group (no markers) for each row.
                // -----------------------------------------------------------------
                // Location for the first sparkline (F2)
                CellArea firstSparklineLocation = CellArea.CreateCellArea("F2", "F2");

                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    $"{sheet.Name}!B2:E11",   // data range for all rows
                    false,                    // data arranged by rows
                    firstSparklineLocation);

                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Add a sparkline for each row (the group already knows the data range)
                for (int row = 1; row <= 10; row++)
                {
                    string sourceRange = $"{sheet.Name}!B{row + 1}:E{row + 1}";
                    int targetRow = row;      // zero‑based row index (row 2 → index 1)
                    int targetColumn = 5;     // column F (zero‑based)
                    sparklineGroup.Sparklines.Add(sourceRange, targetRow, targetColumn);
                }

                // -----------------------------------------------------------------
                // 2. Create a helper range that contains only outlier values.
                // -----------------------------------------------------------------
                // Helper data placed in columns G‑J (indices 6‑9)
                for (int row = 1; row <= 10; row++)
                {
                    for (int col = 1; col <= 4; col++)
                    {
                        double originalValue = sheet.Cells[row, col].DoubleValue;
                        if (originalValue > OutlierThreshold)
                        {
                            sheet.Cells[row, col + 5].PutValue(originalValue); // keep outlier
                        }
                        else
                        {
                            sheet.Cells[row, col + 5].PutValue(string.Empty); // leave empty
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 3. Add a second sparkline group that will display markers only
                //    for the outlier points.
                // -----------------------------------------------------------------
                // Location for the outlier sparkline (K2)
                CellArea outlierSparklineLocation = CellArea.CreateCellArea("K2", "K2");

                int outlierGroupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    $"{sheet.Name}!G2:J11",   // helper range with outliers
                    false,
                    outlierSparklineLocation);

                SparklineGroup outlierGroup = sheet.SparklineGroups[outlierGroupIndex];

                // Add sparklines aligned with the normal ones
                for (int row = 1; row <= 10; row++)
                {
                    string sourceRange = $"{sheet.Name}!G{row + 1}:J{row + 1}";
                    int targetRow = row;
                    int targetColumn = 10; // column K (zero‑based)
                    outlierGroup.Sparklines.Add(sourceRange, targetRow, targetColumn);
                }

                // Show only markers for outliers
                outlierGroup.ShowMarkers = true;
                outlierGroup.MarkersColor = workbook.CreateCellsColor();
                outlierGroup.MarkersColor.Color = Color.Red;
                outlierGroup.LineWeight = 0.0; // hide the line

                // -----------------------------------------------------------------
                // 4. Adjust column widths for better visibility
                // -----------------------------------------------------------------
                sheet.Cells.SetColumnWidth(5, 15);   // column F – normal sparkline
                sheet.Cells.SetColumnWidth(10, 15);  // column K – outlier markers

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "SparklineOutlierMarkersDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
