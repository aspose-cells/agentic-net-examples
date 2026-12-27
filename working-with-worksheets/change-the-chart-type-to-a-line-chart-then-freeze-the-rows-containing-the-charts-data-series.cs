using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartManipulation
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used by the chart.
                //    Column A – Category (labels)
                //    Column B – Values for the first series
                //    Column C – Values for a second series (optional)
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series1");
                sheet.Cells["C1"].PutValue("Series2");

                for (int i = 2; i <= 6; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(i * 10);          // Series1 values
                    sheet.Cells[$"C{i}"].PutValue(i * 12);          // Series2 values
                }

                // -----------------------------------------------------------------
                // 3. Add a chart (initially a Column chart) that uses the data.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                // First series (B2:B6) and second series (C2:C6) share the same categories (A2:A6).
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.Add("C2:C6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // -----------------------------------------------------------------
                // 4. Change the chart type to a Line chart.
                //    The Chart.Type property controls the overall chart type.
                // -----------------------------------------------------------------
                chart.Type = ChartType.Line;

                // -----------------------------------------------------------------
                // 5. Determine the rows that contain the chart's data series.
                //    We will examine each series' Values range and compute the
                //    maximum row index used across all series.
                // -----------------------------------------------------------------
                int maxDataRow = -1; // zero‑based row index

                foreach (Series series in chart.NSeries)
                {
                    // The Values property returns a range string like "B2:B6".
                    string valuesRange = series.Values;
                    if (string.IsNullOrEmpty(valuesRange))
                        continue;

                    // Split the range (it may be a single cell or a multi‑cell range).
                    string[] parts = valuesRange.Split(':');
                    if (parts.Length == 1)
                    {
                        // Single cell – convert directly.
                        CellsHelper.CellNameToIndex(parts[0], out int row, out _);
                        if (row > maxDataRow) maxDataRow = row;
                    }
                    else if (parts.Length == 2)
                    {
                        // Range – we need the end row.
                        CellsHelper.CellNameToIndex(parts[1], out int endRow, out _);
                        if (endRow > maxDataRow) maxDataRow = endRow;
                    }
                }

                // If for some reason we couldn't determine rows, fall back to a safe default.
                if (maxDataRow < 0)
                {
                    Console.WriteLine("Unable to determine data series rows. No freeze applied.");
                }
                else
                {
                    // -----------------------------------------------------------------
                    // 6. Freeze the rows that contain the data series.
                    //    FreezePanes(row, column, freezedRows, freezedColumns) freezes rows above
                    //    the specified cell. To freeze rows 0..maxDataRow we pass:
                    //    row = maxDataRow + 1, column = 0, freezedRows = maxDataRow + 1, freezedColumns = 0.
                    // -----------------------------------------------------------------
                    int rowsToFreeze = maxDataRow + 1; // +1 because row index is zero‑based
                    sheet.FreezePanes(rowsToFreeze, 0, rowsToFreeze, 0);
                    Console.WriteLine($"Frozen the first {rowsToFreeze} rows (0‑based index up to {maxDataRow}).");
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "ChartLineAndFrozenRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}