using System;
using System.Collections.Generic;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ReorderChartSeriesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                const string outputPath = "ReorderedSeriesChart.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data for three series (Series A, B, C)
                // ------------------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series A");
                sheet.Cells["C1"].PutValue("Series B");
                sheet.Cells["D1"].PutValue("Series C");

                // Categories
                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[$"A{i + 2}"].PutValue(categories[i]);
                }

                // Values – make Series C the most important (largest total)
                double[,] values = {
                    { 30, 20, 80 },   // Q1
                    { 40, 25, 90 },   // Q2
                    { 35, 22, 85 },   // Q3
                    { 45, 28, 95 }    // Q4
                };

                for (int row = 0; row < values.GetLength(0); row++)
                {
                    sheet.Cells[row + 1, 1].PutValue(values[row, 0]); // Series A
                    sheet.Cells[row + 1, 2].PutValue(values[row, 1]); // Series B
                    sheet.Cells[row + 1, 3].PutValue(values[row, 2]); // Series C
                }

                // ------------------------------------------------------------
                // 2. Add a column chart and bind the three series
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Add each series individually so we can reference them later
                chart.NSeries.Add("B2:B5", true); // Series A
                chart.NSeries.Add("C2:C5", true); // Series B
                chart.NSeries.Add("D2:D5", true); // Series C

                // Set category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Give each series a friendly name
                chart.NSeries[0].Name = "Series A";
                chart.NSeries[1].Name = "Series B";
                chart.NSeries[2].Name = "Series C";

                // ------------------------------------------------------------
                // 3. Determine the "importance" of each series (here: sum of values)
                // ------------------------------------------------------------
                SeriesCollection seriesCollection = chart.NSeries;
                var seriesSums = new List<(int Index, double Sum)>();

                for (int i = 0; i < seriesCollection.Count; i++)
                {
                    Series s = seriesCollection[i];
                    // Retrieve the values range string (e.g., "B2:B5")
                    string valuesRange = s.Values;

                    // Evaluate the range to get the actual numeric values
                    double sum = 0;
                    Aspose.Cells.Range range = sheet.Cells.CreateRange(valuesRange);
                    foreach (Cell cell in range)
                    {
                        if (cell.Type == CellValueType.IsNumeric)
                            sum += cell.DoubleValue;
                    }
                    seriesSums.Add((i, sum));
                }

                // Sort descending by sum – most important first
                var desiredOrder = seriesSums
                    .OrderByDescending(t => t.Sum)
                    .Select(t => t.Index)
                    .ToArray();

                // ------------------------------------------------------------
                // 4. Reorder the series so that the most important appears first
                // ------------------------------------------------------------
                // Helper to get current position of a series by its name
                int GetCurrentPosition(string seriesName)
                {
                    for (int pos = 0; pos < seriesCollection.Count; pos++)
                    {
                        if (seriesCollection[pos].Name == seriesName)
                            return pos;
                    }
                    return -1;
                }

                // Perform reordering using the newer SwapSeries method
                for (int targetPos = 0; targetPos < desiredOrder.Length; targetPos++)
                {
                    int originalIdx = desiredOrder[targetPos];
                    string seriesName = seriesCollection[originalIdx].Name;
                    int currentPos = GetCurrentPosition(seriesName);

                    if (currentPos != -1 && currentPos != targetPos)
                    {
                        // Swap the series from currentPos to targetPos
                        seriesCollection.SwapSeries(currentPos, targetPos);
                    }
                }

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Series order after reordering (most important first):");
                for (int i = 0; i < seriesCollection.Count; i++)
                {
                    Series s = seriesCollection[i];
                    Console.WriteLine($"  Position {i}: {s.Name}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}